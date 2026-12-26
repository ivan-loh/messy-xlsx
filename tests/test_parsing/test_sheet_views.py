"""Mechanics and output contracts for shared workbook operations."""

import gc
from collections import Counter
from contextlib import contextmanager
from weakref import ref

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import (
    MessyWorkbook,
    MultiSheetOptions,
    MultiSheetParser,
    SheetViews,
    _worksheet,
    read_all_sheets,
    read_excel,
)
from messy_xlsx.cache import get_structure_cache
from messy_xlsx.parsing import XLSXHandler

pytestmark = pytest.mark.contract


@pytest.fixture
def tabs(tmp_path):
    path = tmp_path / "tabs.xlsx"
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name in ("Series", "Empty", "東京", "Summary", "Report"):
        sheet = book.create_sheet(name)
        if name == "Series":
            for n in (0, 2, 5):
                sheet.append([n])
        elif name == "Summary":
            sheet.append(["Row Labels", "Sum of Qty"])
            sheet.append(["West", 3])
        elif name != "Empty":
            sheet.append(["Generated report"])
            sheet.append(["Item code", "Amount", "Start date", "Raw", "Raw"])
            sheet.append(["0007", "1,234.50", "2026-01-01", "  A ", "NA"])
            sheet.append([])
            sheet.append(["0008", "9.75", "2026-01-02", "B", "ok"])
    book.save(path)
    book.close()
    return path


@pytest.fixture
def calls(monkeypatch):
    """Count archive opens, native sheet requests and frame conversions separately."""
    events = Counter()
    loader = _worksheet.CalamineWorkbook
    parse = XLSXHandler.parse

    class Counted:
        @staticmethod
        @contextmanager
        def from_object(source):
            events["open"] += 1
            with loader.from_object(source) as book:
                try:
                    yield Counted(book)
                finally:
                    events["close"] += 1

        def __init__(self, book):
            self.book = book
            self.sheet_names = book.sheet_names

        def get_sheet_by_name(self, name):
            events["decode", name] += 1
            return self.book.get_sheet_by_name(name)

    def record(self, source, sheet, options):
        events["frame", sheet] += 1
        return parse(self, source, sheet, options)

    monkeypatch.setattr(_worksheet, "CalamineWorkbook", Counted)
    monkeypatch.setattr(XLSXHandler, "parse", record)
    return events


@pytest.mark.parametrize("operation", ["views", "bulk", "analysis", "single"])
def test_one_archive_and_at_most_one_decode_per_sheet(tabs, calls, operation):
    parser = MultiSheetParser(tabs)
    if operation == "views":
        with parser.open_views() as views:
            assert [v.info.name for v in views if v.normalized is not None] == [
                "Series",
                "東京",
                "Report",
            ]
    elif operation == "analysis":
        assert len(parser.analyze_sheets()) == 5
    elif operation == "single":
        assert len(read_excel(tabs, "Series")) == 3
    else:
        assert list(parser.parse_all()) == ["Series", "東京", "Report"]
    assert calls["open"] == calls["close"] == 1
    for name in ("Series", "Empty", "東京", "Summary", "Report"):
        visited = operation != "single" or name == "Series"
        # The empty sheet has no coordinates and uses the sparse reader.
        assert calls["decode", name] == int(visited and name != "Empty"), name
        converted = visited and operation != "analysis" and name not in ("Empty", "Summary")
        assert calls["frame", name] == int(converted)
    assert _worksheet._active_book.get() is None
    assert _worksheet._active_read.get() is None


@pytest.mark.parametrize("warm", [False, True])
@pytest.mark.parametrize("numbers", [False, True])
def test_views_match_the_separate_public_calls_and_do_not_alias(tabs, numbers, warm):
    options = MultiSheetOptions(normalize_numbers=numbers)
    parser = MultiSheetParser(tabs, options)
    infos = parser.analyze_sheets()
    cleaned = parser.parse_all()
    unchanged = read_all_sheets(tabs, normalize_numbers=False)
    if not warm:
        get_structure_cache().clear()
    with parser.open_views() as views:
        items = list(views)
    assert [v.info for v in items] == infos
    assert all(isinstance(v, SheetViews) for v in items)
    for v in items:
        info = v.info
        if info.skip_reason:
            assert v.raw is v.normalized is v.numbers_off is None
            continue
        raw = parser.read_raw_sheet(
            info.name, header_row=info.header_row, header_rows=info.header_rows
        )
        for actual, expected in (
            (v.raw, raw),
            (v.normalized, cleaned[info.name]),
            (v.numbers_off, unchanged[info.name]),
        ):
            pd.testing.assert_frame_equal(actual, expected, check_exact=True)
        if info.name == "Series":
            v.normalized.iat[0, 0] = 100
            assert v.raw.iat[0, 0] == v.numbers_off.iat[0, 0] == 0
            v.numbers_off.iat[1, 0] = 101
            assert v.raw.iat[1, 0] == v.normalized.iat[1, 0] == 2
        else:
            assert list(v.raw.columns[-2:]) == ["Raw", "Raw"]
            assert v.raw.iat[0, 3] == "  A "
            assert v.numbers_off["amount"].tolist() == ["1,234.50", "9.75"]
            if numbers:
                assert v.normalized["amount"].tolist() == [1234.5, 9.75]


def test_views_close_early_and_release_previous_buffers(tabs, calls):
    with MultiSheetParser(tabs).open_views() as views:
        first = next(views)
        raw = ref(first.raw)
        del first
        gc.collect()
        assert next(views).info.is_empty
        assert raw() is None
        assert _worksheet._active_read.get() is None
    assert list(views) == []
    assert calls["open"] == calls["close"] == 1
    assert calls["decode", "Report"] == 0


def test_views_propagate_errors_and_close(tabs, calls, monkeypatch):
    def fail(*args, **kwargs):
        raise RuntimeError("stopped")

    monkeypatch.setattr(MultiSheetParser, "_sheet_views", fail)
    with pytest.raises(RuntimeError, match="stopped"), MultiSheetParser(tabs).open_views() as views:
        next(views)
    assert calls["open"] == calls["close"] == 1
    assert _worksheet._active_book.get() is _worksheet._active_read.get() is None


def test_sheet_selection_and_nested_reads_are_isolated(tabs):
    seen = []

    def choose(info):
        seen.append(info.name)
        return info.name == "Report"

    options = MultiSheetOptions(sheets=["Report", "Series", "Empty"], sheet_filter=choose)
    with MultiSheetParser(tabs, options).open_views() as views:
        items = list(views)
    assert seen == ["Series", "Report"]
    assert [item.info.name for item in items] == ["Series", "Empty", "Report"]
    assert [item.raw is not None for item in items] == [False, False, True]
    with MultiSheetParser(tabs).open_views() as views:
        assert next(views).info.name == "Series"
        assert read_excel(tabs, "Report").shape == (2, 5)
        assert [item.info.name for item in views] == ["Empty", "東京", "Summary", "Report"]


@pytest.mark.parametrize("fmt", ["xls", "csv"])
def test_other_input_formats_keep_their_own_inference(tmp_path, fmt):
    path = tmp_path / ("data.xls" if fmt == "xls" else "export.xlsx")
    records = [["Code", "Qty"], ["001", "12"], ["002", "13"]]
    if fmt == "xls":
        xlwt = pytest.importorskip("xlwt")
        book = xlwt.Workbook()
        sheet = book.add_sheet("Data")
        for i, row in enumerate(records):
            for j, value in enumerate(row):
                sheet.write(i, j, value)
        book.save(str(path))
    else:
        path.write_text("\n".join(",".join(row) for row in records))
    parser = MultiSheetParser(path)
    with parser.open_views() as views:
        (v,) = views
    name = v.info.name
    pd.testing.assert_frame_equal(v.normalized, parser.parse_all()[name], check_exact=True)
    pd.testing.assert_frame_equal(
        v.numbers_off, read_all_sheets(path, normalize_numbers=False)[name], check_exact=True
    )
    pd.testing.assert_frame_equal(v.raw, parser.read_raw_sheet(name), check_exact=True)


def test_standalone_workbook_releases_archive_between_bulk_operations(tabs, calls):
    with MessyWorkbook(tabs) as workbook:
        assert calls["open"] == calls["close"] == 1
        for count in (2, 3):
            results, errors = workbook.to_dataframes(include_errors=True)
            assert not errors and list(results) == workbook.sheet_names
            assert calls["open"] == calls["close"] == count
    assert calls["open"] == calls["close"] == 3


def test_views_apply_output_hints_only_to_normalized_data(tabs):
    hints = {"item_code": "INTEGER", "start_date": "TEXT"}
    options = MultiSheetOptions(sheets=["Report"], type_hints=hints)
    with MultiSheetParser(tabs, options).open_views() as views:
        (view,) = views
    assert view.normalized["item_code"].tolist() == [7, 8]
    assert view.normalized["start_date"].tolist() == ["2026-01-01", "2026-01-02"]
    assert view.numbers_off["item_code"].tolist() == ["0007", "0008"]
    assert view.raw["Item code"].dropna().tolist() == ["0007", "0008"]
    assert view.raw["Raw"].iloc[0].tolist() == ["  A ", "NA"]
    assert read_excel(tabs, "Report")["item_code"].tolist() == ["0007", "0008"]
    pd.testing.assert_frame_equal(
        view.normalized, read_all_sheets(tabs, type_hints=hints)["Report"]
    )
