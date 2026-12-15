"""Compare the public workbook results with an isolated copy of the released reader.

Run as a script for the full corpus. Pytest runs small checks of the comparator
itself. The reference and checkout use the same Python and dependencies.
"""

import argparse
import hashlib
import json
import logging
import subprocess
import sys
import tempfile
import warnings
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

import openpyxl
import pandas as pd
import pytest
from defusedxml import ElementTree

ROOT = Path(__file__).resolve().parents[1]
TAG = "v0.11.0"
WHEEL_SHA256 = "318abc98cdc51ed0ec54b98960fa9589f01af8e10eb2d461f8595df9759ecbd4"
pytestmark = pytest.mark.contract


def _digest(data):
    return hashlib.sha256(data).hexdigest()


def _labels(values):
    return _digest(repr([(type(v).__name__, v) for v in values]).encode())


def _frame(df):
    """Fingerprint the ordered axes, storage types, missing cells and values."""
    result = {
        "shape": list(df.shape),
        "columns": _labels(df.columns),
        "index": _digest(pd.util.hash_pandas_object(df.index).values.tobytes()),
        "axis names": [_labels(axis.names) for axis in (df.index, df.columns)],
        "axis dtypes": [str(axis.dtype) for axis in (df.index, df.columns)],
        "dtypes": list(map(str, df.dtypes)),
    }
    # Use positions because raw previews can have duplicate labels. Hash each
    # column independently so failures identify a field without printing data.
    for pos in range(df.shape[1]):
        column = df.iloc[:, pos]
        values = pd.util.hash_pandas_object(column, index=False, categorize=False)
        result[f"column {pos}"] = _digest(values.values.tobytes())
        result[f"nulls {pos}"] = _digest(column.isna().values.tobytes())
        if column.dtype == object:
            result[f"types {pos}"] = _digest(repr([type(v).__name__ for v in column]).encode())
    return result


def _observe(api, path):
    """Keep exact results for each call, including structured failure types."""
    results = {}

    def check(label, operation, describe):
        try:
            value = operation()
        except api.MessyXlsxError as exc:
            results[label] = {"error": type(exc).__name__}
            return None
        results[label] = describe(value)
        return value

    names = check("sheets", lambda: _sheet_names(api, path), lambda v: {"order": _labels(v)})
    if names is None:
        return results
    check("formula caches", lambda: api.formula_cache_counts(path), _mapping)
    check("bulk", lambda: api.read_all_sheets(path), _mapping)
    parser = api.MultiSheetParser(path)
    infos = check("selection", lambda: api.analyze_excel(path), _selection)
    for i, name in enumerate(names):
        check(f"direct {i}", lambda n=name: api.read_excel(path, n), _frame)
        check(f"structure {i}", lambda n=name: api.analyze_structure(path, n), _structure)
        check(
            f"tables {i}",
            lambda n=name: api.read_excel_tables(path, n),
            lambda frames: _mapping(dict(enumerate(frames))),
        )
        if infos is not None:
            info = infos[i]
            check(
                f"preview {i}",
                lambda n=name, s=info: parser.read_raw_sheet(
                    n, header_row=s.header_row, header_rows=s.header_rows
                ),
                _frame,
            )
    return results


def _sheet_names(api, path):
    with api.MessyWorkbook(path) as book:
        return book.sheet_names


def _selection(infos):
    return {
        "order": _labels(info.name for info in infos),
        "dimensions": [[s.row_count, s.col_count] for s in infos],
        "headers": [[s.header_row, s.header_rows] for s in infos],
        "filters": [[s.is_empty, s.is_pivot] for s in infos],
        "reasons": _labels(s.skip_reason for s in infos),
    }


def _structure(info):
    return {
        "bounds": [info.data_start_row, info.data_end_row, info.data_start_col, info.data_end_col],
        "headers": [info.header_row, info.header_rows_count, info.merged_in_headers],
        "tables": [info.num_tables, _labels(info.table_ranges)],
        "hidden": [info.hidden_rows, info.hidden_columns],
        "merged": _labels(info.merged_ranges),
        "locale": [info.detected_locale, info.decimal_separator, info.thousands_separator],
        "formulas": info.has_formulas,
        "selection": [info.suggested_skip_rows, info.suggested_skip_footer],
    }


def _mapping(items):
    result = {"order": _labels(items)}
    for i, value in enumerate(items.values()):
        if isinstance(value, pd.DataFrame):
            result.update({f"sheet {i} {k}": v for k, v in _frame(value).items()})
        else:
            result[f"sheet {i}"] = list(value)
    return result


def _worker(package, inputs, output):
    # Each version gets its own interpreter, import path and structure cache.
    sys.path.insert(0, str(package))
    import messy_xlsx as api

    if not Path(api.__file__).resolve().is_relative_to(package.resolve()):
        raise RuntimeError("Loaded the wrong package")
    paths = json.loads(inputs.read_text())
    # Avoid logging workbook contents when readers recover from malformed
    # inputs. Unexpected exceptions still fail the comparison.
    logging.disable(logging.CRITICAL)
    warnings.simplefilter("ignore")
    cases = []
    for i, name in enumerate(paths):
        try:
            cases.append(_observe(api, inputs.parent / name))
        except Exception as exc:
            raise RuntimeError(f"case {i} raised {type(exc).__name__}") from None
    output.write_text(json.dumps({"version": api.__version__, "cases": cases}))


def _run(package, inputs, output):
    subprocess.run(
        [sys.executable, "-I", "-B", __file__, "--worker", package, inputs, output],
        check=True,
        cwd=inputs.parent,
    )
    return json.loads(output.read_text())


def _reference(wheel, folder):
    if wheel:
        if _digest(wheel.read_bytes()) != WHEEL_SHA256:
            raise ValueError(f"Expected the published {TAG} wheel")
        return wheel.resolve()
    archive = folder / "reference.zip"
    subprocess.run(
        ["git", "archive", "--format=zip", "-o", archive, f"{TAG}:src", "messy_xlsx"],
        cwd=ROOT,
        check=True,
    )
    return archive


def _changes(reference, candidate):
    for i, (before, after) in enumerate(zip(reference, candidate, strict=True)):
        for call in sorted(before.keys() | after.keys()):
            old, new = before.get(call, {}), after.get(call, {})
            if old != new:
                keys = [k for k in sorted(old.keys() | new.keys()) if old.get(k) != new.get(k)]
                yield f"case {i}, {call}, changed {', '.join(keys[:6])}"


def _restored_reference(package, path):
    """Read a disposable copy with only its malformed content types replaced."""
    manifest = "[Content_Types].xml"
    restored = path.with_name(f"restored-{path.name}")
    try:
        with ZipFile(path) as source:
            parts = source.namelist()
            if len(parts) != len(set(parts)):
                return None
            try:
                ElementTree.fromstring(source.read(manifest))
            except ElementTree.ParseError:
                pass
            else:
                return None
            workbook = ElementTree.fromstring(source.read("xl/workbook.xml"))
            sheets = workbook.findall("./{*}sheets/{*}sheet")
            if not sheets:
                return None
            template = openpyxl.Workbook()
            for _ in sheets[1:]:
                template.create_sheet()
            stream = BytesIO()
            template.save(stream)
            template.close()
            with ZipFile(stream) as clean, ZipFile(restored, "w", ZIP_DEFLATED) as target:
                for part in parts:
                    target.writestr(part, (clean if part == manifest else source).read(part))
    except (BadZipFile, KeyError, ElementTree.ParseError):
        return None

    inputs = restored.with_suffix(".json")
    inputs.write_text(json.dumps([restored.name]))
    result = _run(package, inputs, restored.with_suffix(".out"))
    if "v" + result["version"] != TAG:
        raise ValueError("Restored reference version mismatch")
    (case,) = result["cases"]
    return case


def _compare_cases(package, paths, reference, candidate):
    """Accept a recovered table only with independent evidence for the entire result."""
    expected = []
    recoveries = 0
    for path, old, new in zip(paths, reference, candidate, strict=True):
        changed = [key for key in old.keys() | new.keys() if old.get(key) != new.get(key)]
        if (
            changed
            and all(
                call.startswith("tables ")
                and old.get(call) == {"error": "FormatError"}
                and any(k.endswith(" shape") and all(v) for k, v in new.get(call, {}).items())
                for call in changed
            )
            and (restored := _restored_reference(package, path)) == new
        ):
            recoveries += len(changed)
            old = restored
        expected.append(old)
    return list(_changes(expected, candidate)), recoveries


def _fixtures(folder):
    """Use only committed inputs, even if local files are staged or modified."""
    archive = folder / "fixtures.zip"
    subprocess.run(
        ["git", "archive", "--format=zip", "-o", archive, "HEAD", "tests/*.xlsx"],
        cwd=ROOT,
        check=True,
    )
    cases = []
    with ZipFile(archive) as fixtures:
        for entry in fixtures.infolist():
            if entry.filename.lower().endswith(".xlsx"):
                name = f"case-{len(cases)}.xlsx"
                (folder / name).write_bytes(fixtures.read(entry))
                cases.append(name)
    if not cases:
        raise ValueError("No committed workbook inputs found")
    return cases


def compare(wheel):
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cases = _fixtures(folder)
        inputs = folder / "inputs.json"
        inputs.write_text(json.dumps(cases))
        package = _reference(wheel, folder)
        baseline = _run(package, inputs, folder / "release.json")
        if "v" + baseline["version"] != TAG:
            raise ValueError("Reference version mismatch")
        if not any("shape" in case.get("direct 0", {}) for case in baseline["cases"]):
            raise ValueError("The reference reader returned no usable first sheets")
        current = _run(ROOT / "src", inputs, folder / "checkout.json")
        changes, recoveries = _compare_cases(
            package, (folder / name for name in cases), baseline["cases"], current["cases"]
        )
    checks = sum(map(len, baseline["cases"]))
    print(
        f"{len(cases)} tracked workbooks, {checks} calls against {TAG}, "
        f"{recoveries} verified table recoveries, {len(changes)} unexpected differences"
    )
    if changes:
        raise SystemExit("\n".join(changes[:15]))


@pytest.mark.parametrize(
    "change",
    [
        lambda df: df.iloc[::-1].reset_index(drop=True),
        lambda df: df.iloc[:, ::-1],
        lambda df: df.rename(columns={"item": "new"}),
        lambda df: df.astype({"qty": "float64"}),
        lambda df: df.assign(qty=[3, 1, 3]),
        lambda df: df.assign(item=["A", "None", "B"]),
        lambda df: df.set_axis([1, 2, 3]),
        lambda df: df.rename_axis("row"),
    ],
)
def test_equal_dimensions_do_not_hide_regressions(change):
    original = pd.DataFrame({"item": ["A", None, "B"], "qty": [3, 2, 1]})
    before = [{"direct": _frame(original)}]
    assert not list(_changes(before, [{"direct": _frame(original.copy())}]))
    changed = change(original)
    assert changed.shape == original.shape
    assert list(_changes(before, [{"direct": _frame(changed)}]))


def test_equal_text_does_not_hide_scalar_type_changes_or_duplicate_columns():
    original = pd.DataFrame([[1, "1"], [2, "2"]], columns=["same", "same"], dtype=object)
    swapped = original.iloc[:, ::-1]
    assert _frame(original)["dtypes"] == _frame(swapped)["dtypes"]
    assert _frame(original)["types 0"] != _frame(swapped)["types 0"]


def test_selection_and_structured_failures_are_compared():
    before = [{"bulk": _mapping({"X": (0, 1), "Y": (0, 1)}), "direct": {"error": "FormatError"}}]
    after = [{"bulk": _mapping({"Y": (0, 1), "X": (0, 1)}), "direct": {"error": "StructureError"}}]
    assert len(list(_changes(before, after))) == 2


def test_reference_wheel_is_verified_before_import(tmp_path):
    wheel = tmp_path / "substituted.whl"
    wheel.write_bytes(b"different bytes")
    with pytest.raises(ValueError, match="published"):
        _reference(wheel, tmp_path)


def test_verified_recovery_only_replaces_a_broken_manifest(tmp_path, monkeypatch):
    original = BytesIO()
    book = openpyxl.Workbook()
    sheet = book.create_sheet()
    sheet.append(["Qty"])
    sheet.append([7])
    book.save(original)
    book.close()
    manifest = "[Content_Types].xml"
    path = tmp_path / "generated.xlsx"
    with ZipFile(original) as clean, ZipFile(path, "w") as damaged:
        for part in clean.namelist():
            damaged.writestr(part, b"<Types" if part == manifest else clean.read(part))
    untouched = path.read_bytes()
    package = object()
    old = {"tables 1": {"error": "FormatError"}}
    new = {"tables 1": _mapping({0: pd.DataFrame({"Qty": [7]})})}

    def released_reader(source, inputs, output):
        assert source is package
        (name,) = json.loads(inputs.read_text())
        repaired = inputs.parent / name
        assert repaired != path
        with ZipFile(repaired) as restored, ZipFile(original) as expected:
            assert restored.namelist() == expected.namelist()
            for part in expected.namelist():
                assert restored.read(part) == expected.read(part)
        return {"version": TAG.removeprefix("v"), "cases": [new]}

    monkeypatch.setattr(sys.modules[__name__], "_run", released_reader)
    assert _compare_cases(package, [path], [old], [new]) == ([], 1)
    assert path.read_bytes() == untouched
    path.write_bytes(original.getvalue())
    changes, recovered = _compare_cases(package, [path], [old], [new])
    assert len(changes) == 1 and recovered == 0


def test_manifest_repair_cannot_hide_other_differences(monkeypatch):
    failed = {"error": "FormatError"}
    result = _mapping({0: pd.DataFrame({"Qty": [7]})})
    previous = {"tables 0": failed}
    candidate = {"tables 0": result}

    def reject(old, new, restored):
        monkeypatch.setattr(sys.modules[__name__], "_restored_reference", lambda *_: restored)
        changes, recovered = _compare_cases(None, [None], [old], [new])
        assert changes and recovered == 0

    reject(previous, candidate, previous)  # The release still fails after repair.
    reject(previous, {"tables 0": _mapping({0: pd.DataFrame({"Qty": [8]})})}, candidate)
    reject({"tables 0": {"error": "StructureError"}}, candidate, candidate)
    reject({"bulk": failed}, {"bulk": result}, {"bulk": result})
    unrelated = {**candidate, "bulk": result}
    reject({**previous, "bulk": failed}, unrelated, unrelated)
    empty = {"tables 0": _mapping({})}
    reject(previous, empty, empty)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--wheel", type=Path, help=f"Use the published {TAG} wheel instead of Git")
    parser.add_argument("--worker", type=Path, nargs=3, help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        _worker(*args.worker)
    else:
        compare(args.wheel)
