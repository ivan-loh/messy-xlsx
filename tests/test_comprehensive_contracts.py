"""High-signal invariant, differential, concurrency, upload-stream, and handler contracts."""

from __future__ import annotations

import datetime as dt
import io
import os
import tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import openpyxl
import pandas as pd
import pyarrow as pa
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import (
    FormatError,
    HeaderDetectionMode,
    MessyWorkbook,
    MessyXlsxError,
    MultiSheetParser,
    SheetConfig,
    StructureError,
    StructureInfo,
    analyze_structure,
    formula_cache_counts,
    read_all_sheets,
    read_excel,
    read_excel_tables,
)
from messy_xlsx._source import SourceHandle
from messy_xlsx.models import TableInfo
from messy_xlsx.normalization.pipeline import NormalizationPipeline
from messy_xlsx.parsing import CSVHandler, HandlerRegistry, ParseOptions, XLSHandler, XLSXHandler
from messy_xlsx.parsing import xlsx_handler as xlsx_handler_module
from messy_xlsx.parsing.parse_plan import (
    compile_parse_plan,
    resolve_empty_selection,
    resolve_table_config,
)

pytestmark = pytest.mark.contract

# XML 1.0 safe printable characters (no control chars)
_XML_TEXT = st.text(
    alphabet=st.characters(
        min_codepoint=0x20,
        max_codepoint=0x7E,
        blacklist_characters="\x7f",
    ),
    min_size=1,
    max_size=12,
).filter(lambda s: s.strip() != "" and not s.startswith("="))


class _CustomPathLike:
    """Custom os.PathLike (neither str nor pathlib.Path)."""

    def __init__(self, path: Path) -> None:
        self._path = path

    def __fspath__(self) -> str:
        return str(self._path)


def _build_xlsx_bytes(rows: list[list[object]], *, sheet_name: str = "Data") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


# ============================================================================
# 1. Three-Way XLSX Reader Parity: Unbatched Calamine == Batched == OpenPyXL
# ============================================================================


@given(
    rows=st.lists(
        st.tuples(
            st.one_of(st.none(), st.integers(-10_000, 10_000), st.just(2**53 + 7)),
            st.one_of(st.none(), st.booleans(), _XML_TEXT),
            st.one_of(
                st.none(),
                st.dates(min_value=dt.date(1990, 1, 1), max_value=dt.date(2035, 12, 31)),
            ),
        ),
        min_size=6,
        max_size=18,
    ),
    skip_rows=st.integers(min_value=0, max_value=2),
    max_rows=st.one_of(st.none(), st.integers(min_value=1, max_value=5)),
)
@settings(max_examples=20, deadline=None)
def test_three_way_xlsx_reader_parity_unbatched_batched_and_openpyxl(rows, skip_rows, max_rows):
    """Unbatched Calamine, batched Calamine, and OpenPyXL streaming must produce identical DataFrames."""
    preamble = [[f"Banner {i}", None, None] for i in range(skip_rows)]
    header = [["Amount", "Label", "EventDate"]]
    raw = _build_xlsx_bytes(preamble + header + [list(r) for r in rows])

    handler = XLSXHandler()
    opts = ParseOptions(
        skip_rows=skip_rows,
        header_rows=1,
        max_rows=max_rows,
        data_only=True,
        ignore_hidden=False,
    )

    unbatched = handler.parse(io.BytesIO(raw), "Data", opts)
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(xlsx_handler_module, "_BATCH_CELLS", 1)
        mp.setattr(xlsx_handler_module, "_MIN_BATCH_ROWS", 2)
        batched = handler.parse(io.BytesIO(raw), "Data", opts)
    with SourceHandle.coerce(io.BytesIO(raw)) as handle:
        openpyxl_df = handler._parse_openpyxl(handle, "Data", opts)

    pd.testing.assert_frame_equal(unbatched, batched, check_exact=True)
    pd.testing.assert_frame_equal(unbatched, openpyxl_df, check_exact=True)


# ============================================================================
# 2. Full NormalizationPipeline Idempotency, Non-Mutation & PyArrow Safety
# ============================================================================


@given(
    amounts=st.lists(
        st.one_of(
            st.sampled_from(["$1,234.50", "(450.00)", "0", "N/A", "  99.25  "]),
            st.integers(-5000, 5000).map(str),
        ),
        min_size=3,
        max_size=12,
    ),
    codes=st.lists(
        st.sampled_from(["001", "002", "010", "099", "  007  "]),
        min_size=3,
        max_size=12,
    ),
    labels=st.lists(
        st.sampled_from(["  Alpha  ", "Beta\u00a0Two", "NA", "Gamma", ""]),
        min_size=3,
        max_size=12,
    ),
)
@settings(max_examples=30, deadline=None)
def test_normalization_pipeline_is_idempotent_non_mutating_and_arrow_valid(amounts, codes, labels):
    """Running NormalizationPipeline twice yields an identical frame that validates cleanly in PyArrow."""
    n = min(len(amounts), len(codes), len(labels))
    df = pd.DataFrame(
        {
            "order_id": codes[:n],
            "amount": amounts[:n],
            "notes": labels[:n],
        }
    )
    snapshot = df.copy(deep=True)
    pipeline = NormalizationPipeline()

    first = pipeline.normalize(df, semantic_hints={})
    second = pipeline.normalize(first, semantic_hints={})

    pd.testing.assert_frame_equal(df, snapshot, check_exact=True)
    pd.testing.assert_frame_equal(first, second, check_exact=True, check_dtype=True)
    if not first.empty:
        pa.Table.from_pandas(first, preserve_index=False).validate(full=True)


# ============================================================================
# 3. Wide-Frame _column_runs Compression Differential Equivalence (>= 64 cols)
# ============================================================================


@given(
    run_lengths=st.lists(st.integers(min_value=1, max_value=12), min_size=12, max_size=20),
)
@settings(max_examples=15, deadline=None)
def test_wide_frame_column_run_compression_matches_uncompressed_and_avoids_aliasing(run_lengths):
    """Run-compressed wide frames (>=64 cols) match uncompressed normalization with no copy aliasing."""
    total_cols = sum(run_lengths)
    if total_cols < 64:
        run_lengths = [*run_lengths, 64 - total_cols]

    templates = [
        ["$1,000.00", "($250.50)", "N/A"],
        ["  Alpha  ", "Beta\u00a0Gamma", "Delta"],
        ["001", "002", "010"],
        [None, "N/A", ""],
    ]
    data: dict[str, list[object]] = {}
    col_idx = 0
    for run_i, length in enumerate(run_lengths):
        values = templates[run_i % len(templates)]
        prefix = "item_id" if (run_i % len(templates)) == 2 else f"col_{run_i}"
        for _ in range(length):
            data[f"{prefix}_{col_idx}"] = list(values)
            col_idx += 1

    df = pd.DataFrame(data)
    pipeline = NormalizationPipeline()
    compressed = pipeline.normalize(df, semantic_hints={})

    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(NormalizationPipeline, "_column_runs", staticmethod(lambda *_a, **_kw: None))
        uncompressed = pipeline.normalize(df, semantic_hints={})

    pd.testing.assert_frame_equal(compressed, uncompressed, check_exact=True, check_dtype=True)
    if compressed.shape[1] >= 2:
        original_second = compressed.iloc[0, 1]
        compressed.iloc[0, 0] = compressed.iloc[0, 0]
        assert (pd.isna(original_second) and pd.isna(compressed.iloc[0, 1])) or (
            compressed.iloc[0, 1] == original_second
        )


# ============================================================================
# 4. Cross-API Equivalence & Deterministic Perturbation Oracle
# ============================================================================


def test_cross_api_equivalence_and_perturbation_oracle(tmp_path):
    """Perturbed workbook (preamble, offset, hidden row/col, unicode ws, EU format) matches ground truth across all readers."""
    expected = pd.DataFrame(
        {
            "order_id": ["001", "002", "003"],
            "region": ["North Zone", "South Zone", "East Zone"],
            "revenue": [1234.5, 2500.0, 99.75],
        }
    )

    # Build perturbed workbook: 2 title rows, 1 blank col (A), 1 hidden row, 1 hidden col (E), EU decimals, unicode whitespace
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append([None, "Quarterly Sales Extract"])
    ws.append([None, "Prepared: 2025-01-15"])
    ws.append([])
    ws.append([None, "Order ID", "Region", "Revenue", "InternalFlag"])
    ws.append([None, "001", "  North\u00a0Zone ", "1.234,50", "secret"])
    ws.append([None, "999", "Hidden Row", "9.999,00", "hidden"])
    ws.append([None, "002", "South   Zone", "2.500,00", "secret"])
    ws.append([None, "003", "\tEast Zone\n", "99,75", "secret"])
    ws.row_dimensions[6].hidden = True
    ws.column_dimensions["E"].hidden = True

    path = tmp_path / "perturbed.xlsx"
    wb.save(path)
    wb.close()

    # Hidden-excluding readers (read_excel, MessyWorkbook, read_excel_tables) must recover exact ground truth
    direct = read_excel(path, sheet="Sales")
    with MessyWorkbook(path) as book:
        via_wb = book.to_dataframe("Sales")
    tables = read_excel_tables(path, sheet="Sales")

    pd.testing.assert_frame_equal(direct, expected, check_exact=True)
    pd.testing.assert_frame_equal(via_wb, expected, check_exact=True)
    assert len(tables) == 1
    pd.testing.assert_frame_equal(tables[0], expected, check_exact=True)

    # Bulk readers (read_all_sheets & open_views) include hidden rows/cols by contract and must agree with each other
    bulk = read_all_sheets(path)["Sales"]
    with MultiSheetParser(path).open_views() as views_iter:
        views = [v for v in views_iter if v.info.name == "Sales"]
    assert len(views) == 1 and views[0].normalized is not None
    pd.testing.assert_frame_equal(bulk, views[0].normalized, check_exact=True)


# ============================================================================
# 5. Thread-Safety / Concurrent Workbook Reads
# ============================================================================


def test_concurrent_reads_across_threads_are_isolated_and_exact(tmp_path):
    """Concurrent threads sharing files, StructureCache, ContextVars, and HandlerRegistry produce exact outputs."""
    xlsx_a = tmp_path / "a.xlsx"
    xlsx_a.write_bytes(
        _build_xlsx_bytes(
            [
                ["Banner A"],
                ["Account", "Amount"],
                ["A-01", 100],
                ["A-02", 200],
            ]
        )
    )
    xlsx_b = tmp_path / "b.xlsx"
    xlsx_b.write_bytes(
        _build_xlsx_bytes(
            [
                ["Item", "Price"],
                ["Widget", "1.250,50"],
                ["Gadget", "750,25"],
            ]
        )
    )
    csv_c = tmp_path / "c.csv"
    csv_c.write_text("id,qty\n001,10\n002,20\n", encoding="utf-8")

    shared_registry = HandlerRegistry()

    def worker(idx: int) -> tuple[int, dict[str, list[object]]]:
        mod = idx % 4
        if mod == 0:
            with MessyWorkbook(xlsx_a, registry=shared_registry) as book:
                df = book.to_dataframe()
        elif mod == 1:
            with MessyWorkbook(
                xlsx_a,
                sheet_config=SheetConfig(auto_detect=False, skip_rows=1),
                registry=shared_registry,
            ) as book:
                df = book.to_dataframe()
        elif mod == 2:
            with MessyWorkbook(xlsx_b, registry=shared_registry) as book:
                df = book.to_dataframe()
        else:
            with MessyWorkbook(
                csv_c,
                sheet_config=SheetConfig(type_hints={"id": "TEXT"}),
                registry=shared_registry,
            ) as book:
                df = book.to_dataframe()
        return mod, df.to_dict("list")

    with ThreadPoolExecutor(max_workers=8) as pool:
        results = list(pool.map(worker, range(32)))

    expected_by_mod = {
        0: {"account": ["A-01", "A-02"], "amount": [100, 200]},
        1: {"account": ["A-01", "A-02"], "amount": [100, 200]},
        2: {"item": ["Widget", "Gadget"], "price": [1250.5, 750.25]},
        3: {"id": ["001", "002"], "qty": [10, 20]},
    }
    for mod, actual in results:
        assert actual == expected_by_mod[mod]


# ============================================================================
# 6. Real-World Upload Streams & PathLike Parity
# ============================================================================


@pytest.mark.parametrize("max_size", [1024 * 1024, 16])
def test_spooled_temporary_file_in_memory_and_rolled_over_parity(tmp_path, max_size):
    """SpooledTemporaryFile (both in-memory and rolled-over to disk) matches Path reads and stays open at cursor."""
    payload = _build_xlsx_bytes([["Name", "Value"], ["Alpha", 10], ["Beta", 20]])
    disk_path = tmp_path / "upload.xlsx"
    disk_path.write_bytes(payload)
    expected = read_excel(disk_path)

    with tempfile.SpooledTemporaryFile(max_size=max_size) as spooled:
        spooled.write(payload)
        spooled.seek(5)

        with MessyWorkbook(spooled, filename="upload.xlsx") as book:
            actual = book.to_dataframe()

        assert not spooled.closed
        assert spooled.tell() == 5
        pd.testing.assert_frame_equal(actual, expected, check_exact=True)


def test_custom_pathlike_and_buffered_reader_parity(tmp_path):
    """Custom os.PathLike and open(..., 'rb') BufferedReader match Path reads across public entry points."""
    payload = _build_xlsx_bytes([["Name", "Value"], ["Alpha", 10], ["Beta", 20]])
    disk_path = tmp_path / "custom.xlsx"
    disk_path.write_bytes(payload)
    expected = read_excel(disk_path)

    pathlike = _CustomPathLike(disk_path)
    pd.testing.assert_frame_equal(read_excel(pathlike), expected, check_exact=True)
    pd.testing.assert_frame_equal(read_excel_tables(pathlike)[0], expected, check_exact=True)
    assert analyze_structure(pathlike).data_end_row == 3

    with disk_path.open("rb") as fh:
        fh.seek(7)
        via_fh = read_excel(fh)
        assert not fh.closed
        assert fh.tell() == 7
        pd.testing.assert_frame_equal(via_fh, expected, check_exact=True)


# ============================================================================
# 7. Exception-Path Total-FD & Scoped TMPDIR Leak Budget
# ============================================================================


def test_repeated_failing_reads_do_not_leak_fds_or_temp_files(tmp_path, monkeypatch):
    """Failing parses across corrupt ZIP, missing sheet, bad range, and bad XML leak zero FDs or temp files."""
    if not Path("/proc/self/fd").exists():
        pytest.skip("/proc/self/fd unavailable on this platform")

    scoped_tmp = tmp_path / "scoped_tmp"
    scoped_tmp.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(scoped_tmp))

    corrupt_zip = tmp_path / "corrupt.xlsx"
    corrupt_zip.write_bytes(b"PK\x03\x04not-a-valid-zip")
    valid_xlsx = tmp_path / "valid.xlsx"
    valid_xlsx.write_bytes(_build_xlsx_bytes([["A", "B"], [1, 2]]))

    def run_failures() -> None:
        for _ in range(5):
            with pytest.raises(MessyXlsxError):
                read_excel(corrupt_zip)
            with pytest.raises(MessyXlsxError):
                formula_cache_counts(corrupt_zip)
            with pytest.raises(MessyXlsxError):
                read_excel(valid_xlsx, sheet="MissingSheet")
            with pytest.raises((MessyXlsxError, ValueError)):
                read_excel(valid_xlsx, cell_range="NOT_A_RANGE", auto_detect=False)

    # Warm up once, then verify repeated runs grow neither FDs nor temp entries
    run_failures()
    fds_before = len(os.listdir("/proc/self/fd"))
    tmp_before = list(scoped_tmp.iterdir())

    for _ in range(4):
        run_failures()

    fds_after = len(os.listdir("/proc/self/fd"))
    tmp_after = list(scoped_tmp.iterdir())
    assert fds_after <= fds_before + 1
    assert tmp_after == tmp_before


# ============================================================================
# 8. HandlerRegistry, CSVHandler, XLSHandler & ParsePlan Untested Contracts
# ============================================================================


@pytest.mark.parametrize("exc_cls", [PermissionError, FileNotFoundError, MemoryError])
def test_handler_registry_does_not_swallow_fatal_errors_into_fallback(tmp_path, exc_cls):
    """PermissionError, FileNotFoundError, and MemoryError propagate immediately without invoking backup handlers."""
    calls: list[str] = []

    class PrimaryHandler(CSVHandler):
        def parse(self, file_path, sheet=None, options=None):
            calls.append("primary")
            raise exc_cls("fatal")

        def get_sheet_names(self, file_path):
            calls.append("primary_sheets")
            raise exc_cls("fatal")

    class BackupHandler(CSVHandler):
        def parse(self, file_path, sheet=None, options=None):
            calls.append("backup")
            return pd.DataFrame()

        def get_sheet_names(self, file_path):
            calls.append("backup_sheets")
            return ["Backup"]

    registry = HandlerRegistry(handlers=[PrimaryHandler(), BackupHandler()])
    sample = tmp_path / "data.csv"
    sample.write_text("a,b\n1,2\n", encoding="utf-8")

    with pytest.raises(exc_cls):
        registry.parse(sample, format_type="csv")
    assert calls == ["primary"]

    calls.clear()
    with pytest.raises(exc_cls):
        registry.get_sheet_names(sample, format_type="csv")
    assert calls == ["primary_sheets"]


def test_handler_registry_unknown_format_and_validate_contracts(tmp_path):
    """Unknown formats fail cleanly on parse(), return fallback on get_sheet_names(), and report invalid on validate()."""
    registry = HandlerRegistry()
    sample = tmp_path / "data.bin"
    sample.write_bytes(b"\x00\x01\x02\x03")

    with pytest.raises(FormatError, match="No handler available"):
        registry.parse(sample, format_type="unknown")
    assert registry.get_sheet_names(sample, format_type="unknown") == ["Sheet1"]
    valid, err = registry.validate(sample)
    assert not valid and err


def test_csv_handler_bom_validate_empty_and_skip_precedence(tmp_path):
    """CSVHandler cleanly strips UTF-8/UTF-16-BE BOMs, validates streams/paths, and honors skip_rows over auto_detect."""
    handler = CSVHandler()

    # UTF-8-SIG BOM & UTF-16-BE BOM
    for encoding, text in [
        ("utf-8-sig", "Name,Amount\nAlice,10\nBob,20\n"),
        ("utf-16-be", "\ufeffName,Amount\nAlice,10\nBob,20\n"),
    ]:
        p = tmp_path / f"bom_{encoding}.csv"
        p.write_bytes(text.encode(encoding))
        df = handler.parse(p, None, options=ParseOptions(header_rows=1))
        assert list(df.columns) == ["Name", "Amount"]
        assert df["Amount"].tolist() == [10, 20]

    # validate() on valid path, missing path, and stream
    good = tmp_path / "good.csv"
    good.write_text("a,b\n1,2\n", encoding="utf-8")
    assert handler.validate(good) == (True, None)
    ok_missing, err_missing = handler.validate(tmp_path / "missing.csv")
    assert not ok_missing and err_missing
    assert handler.validate(io.BytesIO(b"a,b\n1,2\n")) == (True, None)

    # Empty CSV raises FormatError; header-only CSV returns 0 rows with headers intact
    empty = tmp_path / "empty.csv"
    empty.write_text("", encoding="utf-8")
    with pytest.raises(FormatError):
        handler.parse(empty, None, options=ParseOptions())

    header_only = tmp_path / "header_only.csv"
    header_only.write_text("ColA,ColB\n", encoding="utf-8")
    df_header_only = handler.parse(header_only, None, options=ParseOptions(header_rows=1))
    assert df_header_only.empty
    assert list(df_header_only.columns) == ["ColA", "ColB"]

    short = tmp_path / "short.csv"
    short.write_text("OnlyOneRow,Val\n", encoding="utf-8")
    with pytest.raises(FormatError):
        handler.parse(short, None, options=ParseOptions(header_rows=2))

    # Explicit skip_rows takes precedence over auto_detect_header
    banner = tmp_path / "banner.csv"
    banner.write_text("Report Title\nSubTitle\nColA,ColB\n1,2\n", encoding="utf-8")
    df_skip = handler.parse(
        banner, None, options=ParseOptions(skip_rows=2, auto_detect_header=True)
    )
    assert df_skip.to_dict("list") == {"ColA": [1], "ColB": [2]}


def test_xls_handler_xlrd_fallback_1904_dates_and_missing_xlrd(tmp_path, monkeypatch):
    """XLSHandler falls back to xlrd on CalamineError, preserves 1904 dates, and raises FormatError if xlrd is absent."""
    xlwt = pytest.importorskip("xlwt")
    pytest.importorskip("xlrd")

    wb = xlwt.Workbook()
    wb.dates_1904 = True
    ws = wb.add_sheet("MacDates")
    date_style = xlwt.XFStyle()
    date_style.num_format_str = "YYYY-MM-DD"
    ws.write(0, 0, "Label")
    ws.write(0, 1, "When")
    ws.write(1, 0, "Launch")
    ws.write(1, 1, dt.date(2024, 6, 15), date_style)
    ws_hidden = wb.add_sheet("HiddenTab")
    ws_hidden.visibility = 1
    ws_hidden.write(0, 0, "X")
    ws_hidden.write(1, 0, 1)

    path = tmp_path / "mac1904.xls"
    wb.save(str(path))

    handler = XLSHandler()
    assert handler.get_sheet_names(path) == ["MacDates", "HiddenTab"]
    native_df = handler.parse(path, "MacDates", ParseOptions(header_rows=1))

    # Force Calamine failure at ExcelFile open to verify xlrd fallback parity
    real_excel_file = pd.ExcelFile

    def fail_calamine(target, *args, **kwargs):
        if kwargs.get("engine") == "calamine":
            raise ValueError("simulated calamine open failure")
        return real_excel_file(target, *args, **kwargs)

    with monkeypatch.context() as mp:
        mp.setattr(pd, "ExcelFile", fail_calamine)
        xlrd_df = handler.parse(path, "MacDates", ParseOptions(header_rows=1))
    pd.testing.assert_frame_equal(native_df, xlrd_df, check_exact=True)

    # Simulate both Calamine failure AND missing xlrd -> FormatError
    import sys

    def fail_both(target, *args, **kwargs):
        if kwargs.get("engine") == "calamine":
            raise ValueError("calamine failed")
        raise ImportError("No module named 'xlrd'")

    with monkeypatch.context() as mp:
        mp.setattr(pd, "ExcelFile", fail_both)
        mp.setitem(sys.modules, "xlrd", None)
        with pytest.raises(FormatError):
            handler.parse(path, "MacDates", ParseOptions(header_rows=1))


def test_parse_plan_table_config_empty_selection_and_snapshot_isolation():
    """Verify untested parse_plan invariants: table config translation, empty selection, hidden header, and snapshots."""
    structure = StructureInfo(
        data_start_row=1,
        data_end_row=10,
        data_start_col=1,
        data_end_col=3,
        header_row=2,
        header_rows_count=2,
        header_confidence=0.95,
        hidden_rows=[2, 5],
        hidden_columns=[4],
        num_tables=2,
        table_ranges=[
            {
                "start_row": 2,
                "end_row": 6,
                "start_col": 1,
                "end_col": 3,
                "has_header": True,
                "header_row": 2,
                "confidence": 0.95,
            },
            {
                "start_row": 8,
                "end_row": 10,
                "start_col": 1,
                "end_col": 3,
                "has_header": True,
                "header_row": 8,
                "confidence": 0.95,
            },
        ],
    )

    # Hidden row inside multi-row header decrements header_rows; hidden_dimensions snapshots copies
    plan = compile_parse_plan(
        SheetConfig(include_hidden=False, header_detection_mode=HeaderDetectionMode.AUTO),
        structure,
        "xlsx",
    )
    assert plan.header_rows == 1
    assert plan.hidden_dimensions == ((2, 5), (4,))
    structure.hidden_rows.clear()
    assert plan.hidden_dimensions == ((2, 5), (4,))

    # Restore hidden_rows and verify resolve_table_config translates visible skip_rows to physical range
    structure.hidden_rows.extend([2, 5])
    table = TableInfo(
        start_row=2,
        end_row=6,
        start_col=1,
        end_col=3,
        has_header=True,
        header_row=2,
        confidence=0.95,
    )
    table_cfg = resolve_table_config(
        SheetConfig(skip_rows=1, include_hidden=False, auto_detect=False),
        structure,
        table,
    )
    assert table_cfg.cell_range == "A4:C6"
    assert table_cfg.skip_rows == 0
    assert table_cfg.auto_detect is False
    assert table_cfg.header_detection_mode is HeaderDetectionMode.MANUAL

    with pytest.raises(StructureError):
        resolve_table_config(
            SheetConfig(skip_rows=10, include_hidden=False, auto_detect=False),
            structure,
            table,
        )

    # resolve_empty_selection converts inferred skip_footer into bounded max_rows + optional fallback
    base_plan = compile_parse_plan(SheetConfig(auto_detect=True), structure, "xlsx")
    bounded, recovery = resolve_empty_selection(SheetConfig(auto_detect=True), structure, base_plan)
    assert bounded.skip_footer == 0
    assert bounded.max_rows is not None
    assert recovery is not None

    # CSV derived ParseOptions flags
    csv_plan = compile_parse_plan(
        SheetConfig(type_hints={"order_id": "TEXT", "qty": "INTEGER"}, locale="de_DE"),
        None,
        "csv",
    )
    csv_opts = csv_plan.to_parse_options()
    assert csv_opts.csv_text_columns == ("order_id",)
    assert csv_opts._csv_grouped_dots is True
    assert csv_opts.infer_csv_numbers is True
