"""Regression tests for consumers that compare normalized and raw imports."""

from datetime import datetime

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import (
    MessyWorkbook,
    MultiSheetParser,
    analyze_excel,
    read_all_sheets,
    sanitize_column_name,
)
from messy_xlsx.normalization.dates import DateNormalizer
from messy_xlsx.normalization.missing_values import MissingValueHandler
from messy_xlsx.normalization.pipeline import NormalizationPipeline
from messy_xlsx.parsing.base_handler import ParseOptions
from messy_xlsx.parsing.csv_handler import CSVHandler, MetadataRowDetector

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    ("delimiter", "codec"), [("|", "utf-8"), (";", "latin-1"), ("\t", "utf-8")]
)
def test_upload_csv_instance_delimiter_overrides_are_isolated(tmp_path, delimiter, codec):
    """Upload dispatch can force one column after inspecting the source dialect."""
    path = tmp_path / "regions.csv"
    lines = [
        delimiter.join(pair) for pair in [("City", "Region"), ("Málaga", "South"), ("Lyon", "East")]
    ]
    path.write_bytes(("\n".join(lines) + "\n").encode(codec))
    handler = CSVHandler()
    encoding = handler._detect_encoding(path, "utf-8")
    sample = path.read_text(encoding=encoding)[:8192]
    assert handler._detect_delimiter_from_text(sample) == delimiter

    # These instance overrides are part of the existing 0.9 upload integration.
    no_split = "\x00"
    handler._detect_delimiter = lambda *args, **kwargs: no_split
    handler._detect_delimiter_from_text = lambda *args, **kwargs: no_split
    handler._detect_delimiter_from_bytes = lambda *args, **kwargs: no_split
    skip_rows = MetadataRowDetector().detect_skip_rows(path, encoding, no_split)
    assert skip_rows == 0
    forced = handler.parse(path, None, ParseOptions(skip_rows=skip_rows))
    assert forced.to_dict("list") == {lines[0]: lines[1:]}
    ordinary = CSVHandler().parse(path, None, ParseOptions())
    assert ordinary.to_dict("list") == {"City": ["Málaga", "Lyon"], "Region": ["South", "East"]}


def test_upload_normalization_stages_keep_restorable_text():
    """Preview clients run each stage separately to count and undo changes."""
    frame = pd.DataFrame(
        [
            ["  New   York ", "1,230.50", "2024-02-08", "NA"],
            [" ", None, None, ""],
            ["  Los Angeles", "-2,005.75", "2025-04-19", "NA"],
        ],
        columns=["city", "amount", "invoice_date", "blank"],
    )
    pipeline = NormalizationPipeline(decimal_separator=".", thousands_separator=",")
    hints = pipeline.type_inference.infer_types(frame)
    trimmed = pipeline.whitespace.normalize(frame, False)
    assert frame["city"].iloc[0] == "  New   York "
    counted = MissingValueHandler().normalize(
        trimmed.copy(), drop_empty_rows=False, drop_empty_cols=False
    )
    assert counted.shape == frame.shape
    assert counted["blank"].isna().all() and counted.iloc[1].isna().all()
    cleaned = pipeline.missing.normalize(trimmed.copy(), drop_empty_rows=True, drop_empty_cols=True)
    assert cleaned.columns.tolist() == ["city", "amount", "invoice_date"]
    assert cleaned["city"].tolist() == ["New York", "Los Angeles"]
    parsed = pipeline.numbers.normalize(cleaned, hints)
    assert parsed["amount"].tolist() == [1230.5, -2005.75]
    assert cleaned["amount"].tolist() == ["1,230.50", "-2,005.75"]
    parsed["amount"] = cleaned["amount"].reset_index(drop=True)

    dates = DateNormalizer()
    series = parsed["invoice_date"]
    assert dates._looks_like_text_dates(series, "invoice_date")
    assert dates._detect_date_format(series) is not None
    assert dates._detect_date_format(pd.Series(["2025-04", "2025-05"])) is None
    parsed["invoice_date"] = dates._convert_text_dates(series)
    result = pipeline.type_coercion.normalize(parsed)
    assert result["invoice_date"].tolist() == [datetime(2024, 2, 8), datetime(2025, 4, 19)]
    assert result["amount"].tolist() == ["1,230.50", "-2,005.75"]


def test_upload_preview_raw_and_normalized_reads(tmp_path):
    path = tmp_path / "sales.xlsx"
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Sales"
    sheet.append(["Quarterly sales"])
    sheet.append(["Item ID", "Qty", "Amount", "Note", "Period", "Code", "Submitted"])
    sheet.append(["000122", "1,000", 50.25, "NA", None, 7, datetime(2026, 4, 3)])
    sheet.append([])
    sheet.append(["000123", "2,000", 72.75, "Reviewed", None, "A", datetime(2026, 4, 4)])
    wb.save(path)
    wb.close()

    (info,) = analyze_excel(path)
    assert (info.name, info.header_row, info.row_count, info.column_count) == ("Sales", 1, 5, 7)
    clean = read_all_sheets(path)["Sales"]
    numbers_off = read_all_sheets(path, sheets=["Sales"], normalize_numbers=False)["Sales"]
    assert clean.columns.equals(numbers_off.columns)
    assert clean.index.equals(numbers_off.index)
    assert clean["qty"].tolist() == [1000, 2000]
    assert numbers_off["qty"].tolist() == ["1,000", "2,000"]
    assert numbers_off["item_id"].tolist() == ["000122", "000123"]
    assert "period" not in clean
    assert clean["note"].isna().tolist() == [True, False]
    assert clean["submitted"].tolist() == [datetime(2026, 4, 3), datetime(2026, 4, 4)]

    # Existing upload clients pass a str to the 0.9 parser's raw handler.
    parser = MultiSheetParser(str(path))
    raw = parser._handler.parse(str(path), "Sales", ParseOptions(skip_rows=1, header_rows=1))
    pd.testing.assert_frame_equal(raw, parser.read_raw_sheet("Sales", header_row=info.header_row))
    assert raw.shape == (3, 7)
    assert raw["Period"].isna().all()
    assert raw.iloc[1].isna().all()
    assert raw["Note"].iloc[0] == "NA"
    assert raw["Code"].dropna().tolist() == [7, "A"]
    with pytest.raises(ValueError, match="header_row"):
        parser.read_raw_sheet("Sales", header_row=-1)


def test_raw_handler_legacy_xls(tmp_path):
    xlwt = pytest.importorskip("xlwt")
    path = tmp_path / "legacy.xls"
    wb = xlwt.Workbook()
    sheet = wb.add_sheet("Data")
    for i, row in enumerate([["Generated on: Monday"], ["Name", "Number"], ["A", 42]]):
        for j, value in enumerate(row):
            sheet.write(i, j, value)
    wb.save(str(path))
    parser = MultiSheetParser(path)
    raw = parser._handler.parse(str(path), "Data", ParseOptions(skip_rows=1))
    assert raw.to_dict("list") == {"Name": ["A"], "Number": [42]}
    pd.testing.assert_frame_equal(raw, parser.read_raw_sheet("Data", header_row=1))


def test_analyze_and_filter_avoid_redundant_dataframes(tmp_path, monkeypatch):
    path = tmp_path / "report.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name in ("Sales", "Purchases", "Expenses"):
        sheet = wb.create_sheet(name)
        sheet.append(["Name", "Amount"])
        sheet.append(["Alex", 20])
    wb.save(path)
    wb.close()

    analyzed, parsed = [], []
    get_structure = MessyWorkbook.get_structure
    to_dataframe = MessyWorkbook.to_dataframe

    def analyze(self, sheet):
        analyzed.append(sheet)
        return get_structure(self, sheet)

    def parse(self, sheet, config):
        parsed.append(sheet)
        return to_dataframe(self, sheet, config)

    monkeypatch.setattr(MessyWorkbook, "get_structure", analyze)
    monkeypatch.setattr(MessyWorkbook, "to_dataframe", parse)
    assert len(analyze_excel(path)) == 3
    assert not parsed
    analyzed.clear()
    assert list(read_all_sheets(path, sheets=["Expenses", "Sales"])) == ["Sales", "Expenses"]
    assert analyzed == parsed == ["Sales", "Expenses"]


def test_independent_multi_sheet_normalization_switches(tmp_path):
    path = tmp_path / "dates.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Order Date", "City", "Amount"])
    dates = ["2026-04-03", "2026-04-04"]
    cities = [" New   York ", " Los  Angeles "]
    amounts = [22, 33]
    for date, city, amount in zip(dates, cities, amounts, strict=True):
        wb.active.append([date, city, str(amount)])
    wb.save(path)
    wb.close()
    for options in (
        {},
        {"normalize_dates": False},
        {"normalize_whitespace": False},
        {"normalize_dates": False, "normalize_whitespace": False},
    ):
        result = read_all_sheets(path, **options)["Sheet"]
        expected_dates = (
            [datetime.fromisoformat(value) for value in dates]
            if options.get("normalize_dates", True)
            else dates
        )
        expected_cities = (
            [" ".join(city.split()) for city in cities]
            if options.get("normalize_whitespace", True)
            else cities
        )
        assert result.to_dict("list") == {
            "order_date": expected_dates,
            "city": expected_cities,
            "amount": amounts,
        }, options


def test_duplicate_suffixes_and_truncation_remain_unique(tmp_path):
    path = tmp_path / "names.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Amount", "Amount_1", "Amount", "x" * 301, "x" * 302])
    wb.active.append([1, 2, 3, 4, 5])
    wb.save(path)
    wb.close()
    frame = read_all_sheets(path)["Sheet"]
    assert frame.columns.is_unique
    parser = MultiSheetParser(path)
    legacy = parser._handler.parse(str(path), "Sheet", ParseOptions())
    assert [sanitize_column_name(col) for col in legacy.columns] == frame.columns.tolist()
    raw = parser.read_raw_sheet("Sheet")
    assert list(raw.columns[:3]) == ["Amount", "Amount_1", "Amount"]
    assert list(frame.columns[:3]) == ["amount", "amount_1", "amount_2"]
    assert max(map(len, frame.columns)) == 300
    assert frame.iloc[0].tolist() == [1, 2, 3, 4, 5]


def test_detail_sheet_with_totals_is_not_skipped_as_a_pivot(tmp_path):
    path = tmp_path / "with-total.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Sales"
    wb.active.append(["City", "Amount"])
    wb.active.append(["London", 10])
    wb.active.append(["Grand Total", 10])
    pivot = wb.create_sheet("Pivot")
    pivot.append(["City", "Sum of sales"])
    pivot.append(["London", 10])
    pivot.append(["Grand Total", 10])
    wb.save(path)
    wb.close()
    assert [info.is_pivot for info in analyze_excel(path)] == [False, True]
    assert list(read_all_sheets(path)) == ["Sales"]


@pytest.mark.parametrize("use_xlrd", [True, False])
def test_xls_text_preserved_with_or_without_optional_xlrd(tmp_path, monkeypatch, use_xlrd):
    import sys

    xlwt = pytest.importorskip("xlwt")
    path = tmp_path / "no-extra.xls"
    wb = xlwt.Workbook()
    sheet = wb.add_sheet("Sales")
    for i, row in enumerate(
        [["Name", "Amount", "Note"], ["000012", 10, "NA"], ["000013", 20, "ok"]]
    ):
        for j, value in enumerate(row):
            sheet.write(i, j, value)
    wb.save(str(path))
    if use_xlrd:
        pytest.importorskip("xlrd")
        excel_file = pd.ExcelFile

        def force_fallback(backend, engine):
            if engine == "calamine":
                raise ValueError("Unsupported by the first reader")
            return excel_file(backend, engine=engine)

        monkeypatch.setattr(pd, "ExcelFile", force_fallback)
    else:
        monkeypatch.setitem(sys.modules, "xlrd", None)
    result = read_all_sheets(path, normalize_numbers=False)["Sales"]
    assert result["name"].tolist() == ["000012", "000013"]
    assert result["amount"].tolist() == [10, 20]
    raw = MultiSheetParser(path).read_raw_sheet("Sales")
    assert raw["Note"].tolist() == ["NA", "ok"]


@pytest.mark.parametrize("method", ["single", "all", "specific"])
def test_native_sheet_decoded_once_per_parse(tmp_path, monkeypatch, method):
    from messy_xlsx import _worksheet, read_excel

    path = tmp_path / "reuse.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Name", "Amount"])
    wb.active.append(["Alex", 1])
    wb.active.append(["Bill", 2])
    wb.active.merge_cells("A2:A3")
    wb.save(path)
    wb.close()

    loads = []
    native = _worksheet.CalamineWorkbook

    class Reader:
        @staticmethod
        def from_object(source):
            loads.append(source)
            return native.from_object(source)

    monkeypatch.setattr(_worksheet, "CalamineWorkbook", Reader)
    for count in (1, 2):
        if method == "single":
            frame = read_excel(path)
        elif method == "all":
            frame = read_all_sheets(path)["Sheet"]
        else:
            frame = MultiSheetParser(path).parse_sheet("Sheet")
        assert frame["name"].tolist() == ["Alex", "Alex"]
        assert frame["amount"].tolist() == [1, 2]
        assert len(loads) == count
        assert _worksheet._active_read.get() is None


def test_worksheet_handoff_does_not_survive_a_skipped_sheet_or_exception(tmp_path, monkeypatch):
    from messy_xlsx import _worksheet

    path = tmp_path / "reuse.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Name", "Amount"])
    wb.active.append(["A", 1])
    wb.save(path)
    wb.close()
    assert read_all_sheets(path, min_rows=10) == {}
    assert _worksheet._active_read.get() is None

    def fail(*args, **kwargs):
        raise ValueError("stopped")

    monkeypatch.setattr(MultiSheetParser, "_parse_sheet", fail)
    with pytest.raises(ValueError, match="stopped"):
        read_all_sheets(path)
    assert _worksheet._active_read.get() is None
