"""Compare the public workbook results with an isolated copy of the released reader.

Run as a script for the full corpus. Pytest runs small checks of the comparator
itself. The reference and checkout use the same Python and dependencies.
"""

import argparse
import hashlib
import json
import logging
import re
import subprocess
import sys
import tempfile
import warnings
from pathlib import Path
from zipfile import ZipFile

import openpyxl
import pandas as pd
import pytest

pytestmark = pytest.mark.contract

ROOT = Path(__file__).resolve().parents[1]
TAG = "v0.13.0"
WHEEL_SHA256 = "a9e3571c406c1fc33d79ad0db2ee2bd48740a190510a38cb32b5b92ecaec2496"
_INDEPENDENT_EXCEL_DATE_FLOOR = 18264  # 1950-01-01
_INDEPENDENT_DATE_HEADS = frozenset({"date", "dates", "datetime", "timestamp", "timestamps"})


def _digest(data):
    return hashlib.sha256(data).hexdigest()


def _labels(values):
    return _digest(repr([(type(v).__name__, v) for v in values]).encode())


def _column_hash(series):
    values = pd.util.hash_pandas_object(series, index=False, categorize=False)
    return _digest(values.values.tobytes())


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
        result[f"column {pos}"] = _column_hash(column)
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


def _extract_changed_columns(old_frame, new_frame, prefix=""):
    """Return changed column positions if ONLY matching column values and dtypes differ."""
    if not isinstance(old_frame, dict) or not isinstance(new_frame, dict):
        return None
    if "error" in old_frame or "error" in new_frame:
        return None

    changed_keys = [
        k for k in old_frame.keys() | new_frame.keys() if old_frame.get(k) != new_frame.get(k)
    ]
    if not changed_keys:
        return []

    dtypes_key = f"{prefix}dtypes"
    old_dtypes = old_frame.get(dtypes_key)
    new_dtypes = new_frame.get(dtypes_key)
    if not isinstance(old_dtypes, list) or not isinstance(new_dtypes, list):
        return None
    if len(old_dtypes) != len(new_dtypes):
        return None

    cols = []
    for key in changed_keys:
        if key == dtypes_key:
            continue
        col_prefix = f"{prefix}column "
        if not key.startswith(col_prefix):
            return None
        try:
            pos = int(key.removeprefix(col_prefix))
        except ValueError:
            return None
        if old_dtypes[pos] == new_dtypes[pos]:
            return None
        cols.append((pos, old_dtypes[pos], new_dtypes[pos]))

    # Reject sibling-column dtype regressions where value hashes happened to match.
    dtype_changed_positions = {
        pos for pos in range(len(old_dtypes)) if old_dtypes[pos] != new_dtypes[pos]
    }
    if not cols or dtype_changed_positions != {pos for pos, _, _ in cols}:
        return None
    return cols


def _independent_is_date_header(name):
    tokens = [t for t in re.split(r"[^a-z0-9]+", str(name).lower()) if t]
    return bool(tokens and tokens[-1] in _INDEPENDENT_DATE_HEADS)


def _independent_raw_frame(path, sheet_name):
    """Read raw cell values directly via openpyxl, independent of messy_xlsx."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        rows = list(wb[sheet_name].iter_rows(values_only=True))
    finally:
        wb.close()
    if len(rows) < 2:
        return None
    headers = [str(v) if v is not None else "" for v in rows[0]]
    return pd.DataFrame(rows[1:], columns=headers)


def _verify_date_normalization_column(
    raw_col, norm_col, col_name, old_dtype, new_dtype, old_col_hash
):
    """Independently prove a column change from raw openpyxl cells and old/new hashes."""
    if len(raw_col) != len(norm_col):
        return False
    if not raw_col.isna().equals(norm_col.isna()):
        return False
    raw_non_null = raw_col.dropna()
    norm_non_null = norm_col.dropna()
    if raw_non_null.empty:
        return False

    is_date_head = _independent_is_date_header(col_name)

    # Fix 1: v0.13.0 falsely converted non-date integer columns (e.g. days_outstanding)
    # into 1900s Excel serial dates; the checkout preserves the exact raw integers.
    if old_dtype.startswith("datetime64") and new_dtype in ("int64", "Int64", "float64"):
        if is_date_head:
            return False
        raw_num = pd.to_numeric(raw_non_null, errors="coerce")
        if (
            raw_num.isna().any()
            or not ((raw_num >= 1) & (raw_num < _INDEPENDENT_EXCEL_DATE_FLOOR)).all()
        ):
            return False
        if not bool((raw_num.to_numpy() == norm_non_null.to_numpy()).all()):
            return False
        old_unit = "ns" if "[ns]" in old_dtype else "us"
        simulated_old = pd.to_datetime(
            pd.to_numeric(raw_col, errors="coerce"), unit="D", origin="1899-12-30"
        ).astype(f"datetime64[{old_unit}]")
        return _column_hash(simulated_old) == old_col_hash

    # Fix 2: v0.13.0 failed to parse named datetime columns (e.g. entered_stage_datetime)
    # leaving them as raw strings; the checkout parses every non-null value to datetime64.
    if old_dtype in ("str", "object", "string") and new_dtype.startswith("datetime64"):
        if not is_date_head:
            return False
        reparsed = pd.to_datetime(raw_col, errors="coerce")
        if not reparsed.isna().equals(norm_col.isna()):
            return False
        if not bool((reparsed.dropna().to_numpy() == norm_non_null.to_numpy()).all()):
            return False
        simulated_old = raw_col.astype(old_dtype) if old_dtype != "object" else raw_col
        return _column_hash(simulated_old) == old_col_hash

    return False


def _load_checkout_api():
    src = str(ROOT / "src")
    if src not in sys.path:
        sys.path.insert(0, src)
    import messy_xlsx as current_api

    return current_api


def _verify_frame_pair(path, sheet_name, norm_df, old_sub, new_sub, prefix=""):
    """Verify candidate fingerprint matches norm_df and every changed column is proven."""
    expected_new = {f"{prefix}{k}": v for k, v in _frame(norm_df).items()}
    if expected_new != new_sub:
        return False
    cols = _extract_changed_columns(old_sub, new_sub, prefix=prefix)
    if not cols:
        return False
    raw_df = _independent_raw_frame(path, sheet_name)
    if raw_df is None or raw_df.shape != norm_df.shape:
        return False
    for pos, old_dt, new_dt in cols:
        old_col_hash = old_sub.get(f"{prefix}column {pos}")
        if not _verify_date_normalization_column(
            raw_df.iloc[:, pos],
            norm_df.iloc[:, pos],
            str(norm_df.columns[pos]),
            old_dt,
            new_dt,
            old_col_hash,
        ):
            return False
    return True


def _verify_case_date_fixes(path, old_case, new_case):
    """Accept only independently proven date-normalization fixes on normalized DataFrame calls."""
    current_api = _load_checkout_api()

    changed_calls = [
        k for k in old_case.keys() | new_case.keys() if old_case.get(k) != new_case.get(k)
    ]
    if not changed_calls:
        return False

    # Metadata, structure, formula cache, selection, and raw preview calls must never drift.
    if not all(c == "bulk" or c.startswith(("direct ", "tables ")) for c in changed_calls):
        return False

    with current_api.MessyWorkbook(path) as wb:
        sheet_names = wb.sheet_names

    for call in changed_calls:
        old_val, new_val = old_case.get(call), new_case.get(call)
        if call.startswith("direct "):
            idx = int(call.split()[1])
            norm_df = current_api.read_excel(path, sheet_names[idx])
            if not _verify_frame_pair(path, sheet_names[idx], norm_df, old_val, new_val):
                return False
        else:
            if not isinstance(old_val, dict) or not isinstance(new_val, dict):
                return False
            if old_val.get("order") != new_val.get("order"):
                return False
            changed_subkeys = [
                k for k in old_val.keys() | new_val.keys() if old_val.get(k) != new_val.get(k)
            ]
            sheet_indices = set()
            for key in changed_subkeys:
                parts = key.split()
                if len(parts) < 3 or parts[0] != "sheet":
                    return False
                sheet_indices.add(int(parts[1]))
            if call == "bulk":
                frames = list(current_api.read_all_sheets(path).items())
            else:
                tab_idx = int(call.split()[1])
                frames = [
                    (sheet_names[tab_idx], frame)
                    for frame in current_api.read_excel_tables(path, sheet_names[tab_idx])
                ]
            for sub_i in sheet_indices:
                prefix = f"sheet {sub_i} "
                sub_old = {k: v for k, v in old_val.items() if k.startswith(prefix)}
                sub_new = {k: v for k, v in new_val.items() if k.startswith(prefix)}
                sheet_name, norm_df = frames[sub_i]
                if not _verify_frame_pair(
                    path, sheet_name, norm_df, sub_old, sub_new, prefix=prefix
                ):
                    return False
    return True


def _compare_cases(paths, reference, candidate):
    """Accept an intentional improvement only with independent raw-cell proof."""
    expected = []
    verified_fixes = 0
    for path, old, new in zip(paths, reference, candidate, strict=True):
        if old != new and path is not None and _verify_case_date_fixes(path, old, new):
            changed = sum(1 for k in old.keys() | new.keys() if old.get(k) != new.get(k))
            verified_fixes += changed
            old = new
        expected.append(old)
    return list(_changes(expected, candidate)), verified_fixes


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
        changes, verified_fixes = _compare_cases(
            [folder / name for name in cases], baseline["cases"], current["cases"]
        )
    checks = sum(map(len, baseline["cases"]))
    print(
        f"{len(cases)} tracked workbooks, {checks} calls against {TAG}, "
        f"{verified_fixes} verified date-normalization fixes, {len(changes)} unexpected differences"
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


def test_date_fix_verifier_accepts_proven_fixes_and_rejects_regressions(tmp_path):
    """Date-normalization verifier proves raw values + hashes and blocks all regression smuggling."""
    path = tmp_path / "dates.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["days_outstanding", "entered_stage_datetime", "invoice_date", "label"])
    ws.append([120, "2024-10-01 07:44:00", "2024-01-28", "alpha"])
    ws.append([338, "2024-10-03 19:18:00", "2024-03-03", "beta"])
    wb.save(path)
    wb.close()

    import messy_xlsx as api

    actual = api.read_excel(path)
    old_df = actual.copy()
    old_df["days_outstanding"] = pd.to_datetime(
        old_df["days_outstanding"], unit="D", origin="1899-12-30"
    )
    old_df["entered_stage_datetime"] = pd.Series(
        ["2024-10-01 07:44:00", "2024-10-03 19:18:00"], dtype="str"
    )

    changes, fixes = _compare_cases(
        [path], [{"direct 0": _frame(old_df)}], [{"direct 0": _frame(actual)}]
    )
    assert changes == [] and fixes == 1

    # Regression 1: turning a genuine date column (invoice_date) into int64 must be REJECTED
    regressed_new = actual.copy()
    regressed_new["invoice_date"] = pd.Series([1, 2], dtype="int64")
    changes_reg, fixes_reg = _compare_cases(
        [path], [{"direct 0": _frame(actual)}], [{"direct 0": _frame(regressed_new)}]
    )
    assert len(changes_reg) == 1 and fixes_reg == 0

    # Regression 2: sibling-column dtype smuggling alongside a real fix must be REJECTED
    smuggled = actual.copy()
    smuggled["label"] = smuggled["label"].astype("string")
    changes_sib, fixes_sib = _compare_cases(
        [path], [{"direct 0": _frame(old_df)}], [{"direct 0": _frame(smuggled)}]
    )
    assert len(changes_sib) == 1 and fixes_sib == 0

    # Regression 3: corrupted candidate values in the changed column must be REJECTED
    corrupted = actual.copy()
    corrupted["days_outstanding"] = pd.Series([999999, 888888], dtype="int64")
    changes_cor, fixes_cor = _compare_cases(
        [path], [{"direct 0": _frame(old_df)}], [{"direct 0": _frame(corrupted)}]
    )
    assert len(changes_cor) == 1 and fixes_cor == 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--wheel", type=Path, help=f"Use the published {TAG} wheel instead of Git")
    parser.add_argument("--worker", type=Path, nargs=3, help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        _worker(*args.worker)
    else:
        compare(args.wheel)
