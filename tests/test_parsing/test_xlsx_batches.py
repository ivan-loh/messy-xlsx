"""Whole-column inference and bounded Python storage on tall worksheets."""

from contextlib import contextmanager
from datetime import datetime, timedelta
from io import BytesIO
from weakref import WeakSet
from zipfile import ZipFile

import pandas as pd
import pytest

from messy_xlsx import read_excel
from messy_xlsx.parsing import ParseOptions, XLSXHandler, xlsx_handler

pytestmark = pytest.mark.contract


@pytest.fixture
def small_batches(monkeypatch):
    """Run real native reads with multiple chunks on small generated sheets."""
    monkeypatch.setattr(xlsx_handler, "_BATCH_CELLS", 1)
    monkeypatch.setattr(xlsx_handler, "_MIN_BATCH_ROWS", 4)


def test_tall_sheet_never_builds_a_full_python_grid(monkeypatch, literal_workbook):
    width = 4
    height = 257
    capacity = 16
    source = literal_workbook(
        [["ID", "Label", "Value", "Enabled"]]
        + [[n, f"Label {n}", n + 0.25, n % 2 == 0] for n in range(height)],
        position=7,
    )
    real_sheet = xlsx_handler.calamine_sheet
    live = WeakSet()
    peak = 0

    class Row(list):
        __hash__ = object.__hash__

    class MeasuredSheet:
        def __init__(self, worksheet):
            self.worksheet = worksheet

        def __getattr__(self, name):
            return getattr(self.worksheet, name)

        def to_python(self, *args, **kwargs):
            pytest.fail("A tall sheet requested a second complete grid")

        def iter_rows(self):
            nonlocal peak
            for values in self.worksheet.iter_rows():
                row = Row(values)
                live.add(row)
                peak = max(peak, len(live))
                yield row

    @contextmanager
    def measured_sheet(*args, **kwargs):
        with real_sheet(*args, **kwargs) as worksheet:
            yield MeasuredSheet(worksheet)

    monkeypatch.setattr(xlsx_handler, "calamine_sheet", measured_sheet)
    monkeypatch.setattr(xlsx_handler, "_BATCH_CELLS", capacity * width)
    monkeypatch.setattr(xlsx_handler, "_MIN_BATCH_ROWS", 1)

    result = XLSXHandler().parse(source, "Sheet", ParseOptions())
    assert result["ID"].tolist() == list(range(height))
    assert result["Label"].tolist() == [f"Label {n}" for n in range(height)]
    assert result["Value"].tolist() == [n + 0.25 for n in range(height)]
    assert result["Enabled"].tolist() == [n % 2 == 0 for n in range(height)]
    assert 0 < peak <= capacity + 2  # one header and one iterator look-ahead
    assert source.tell() == 7 and not source.closed


def test_late_text_preserves_original_integers_dates_and_nulls(literal_workbook, small_batches):
    stamp = datetime(2024, 2, 29, 17, 2, 3, 125000)
    rows = [
        [
            None if n == 2 else n,
            stamp + timedelta(days=n) if n != 1 else None,
            None if n < 4 else f"{n:06d}",
            n / 2 if n > 6 else n,
            n % 2 == 0,
            stamp + timedelta(days=n),
        ]
        for n in range(11)
    ]
    rows.append(["pending", "not submitted", "000123", 1.25, None, stamp])
    labels = ["Mixed", "Mixed", "ID", "Amount", "Flag", "Created"]
    source = literal_workbook([labels, *rows])
    actual = XLSXHandler().parse(source, "Sheet", ParseOptions())
    pd.testing.assert_frame_equal(actual, pd.DataFrame(rows, columns=labels), check_exact=True)
    assert type(actual.iat[0, 0]) is int
    assert actual.iat[2, 0] is None
    assert type(actual.iat[0, 1]) is datetime
    assert actual.iat[0, 1] == stamp
    assert actual.iat[1, 1] is None
    assert actual.iat[0, 5].microsecond == stamp.microsecond
    assert actual.iat[-1, 2] == "000123"


@pytest.mark.parametrize("header_rows", [0, 1, 2])
@pytest.mark.parametrize("max_rows", [None, 11])
def test_batched_limits_headers_and_custom_nulls(
    literal_workbook, small_batches, header_rows, max_rows
):
    headers = [["Order", "Product"], ["ID", "Name"]][:header_rows]
    rows = [[f"{n:05d}", "Product" if n % 4 == 0 else f"Item {n}"] for n in range(19)]
    source = literal_workbook([["Title"], *headers, *rows, ["Total", 19]])
    options = ParseOptions(
        skip_rows=1,
        header_rows=header_rows,
        skip_footer=1,
        max_rows=max_rows,
        na_values=["Product"],
    )
    labels = [["col_0", "col_1"], ["Order", "Product"], ["Order__ID", "Product__Name"]][header_rows]
    actual = XLSXHandler().parse(source, "Sheet", options)
    expected = [[code, None if name == "Product" else name] for code, name in rows[:max_rows]]
    pd.testing.assert_frame_equal(actual, pd.DataFrame(expected, columns=labels), check_exact=True)


@pytest.mark.parametrize("width", [1, 2])
def test_batched_all_columns_changed_across_batches(literal_workbook, small_batches, width):
    """When every column changes dtype across batches, re-inference still reconstructs exact data."""
    headers = [f"Col{i}" for i in range(width)]
    rows = [[n + i for i in range(width)] for n in range(10)]
    rows.append([None for _ in range(width)])
    rows.append([f"late-{i}" for i in range(width)])
    source = literal_workbook([headers, *rows])
    actual = XLSXHandler().parse(source, "Sheet", ParseOptions())
    pd.testing.assert_frame_equal(actual, pd.DataFrame(rows, columns=headers), check_exact=True)
    assert type(actual.iat[0, 0]) is int
    assert actual.iat[-2, 0] is None
    assert actual.iat[-1, 0] == "late-0"


@pytest.mark.parametrize("strategy", ["fill", "first_only", "skip"])
def test_tall_sheet_with_merge_spanning_batch_boundary(small_batches, strategy):
    """Tall sheet with merged cells across batch boundaries preserves merge semantics."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Group", "Row"])
    for n in range(1, 18):
        ws.append(["SpanA" if n == 1 else None, n])
    ws.merge_cells("A2:A15")
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)

    actual = XLSXHandler().parse(buf, "Sheet", ParseOptions(merge_strategy=strategy))
    assert actual["Row"].tolist() == list(range(1, 18))
    if strategy == "fill":
        assert actual["Group"].iloc[:14].tolist() == ["SpanA"] * 14
    else:
        assert actual["Group"].iloc[0] == "SpanA"
        assert actual["Group"].iloc[1:14].isna().all()
    assert actual["Group"].iloc[14:].isna().all()


@pytest.mark.parametrize("number", [2**53 + 1, -(2**53 + 3), 2**63 + 7])
def test_late_oversized_xml_integer_with_nulls_uses_exact_fallback(
    literal_workbook, small_batches, number
):
    source = literal_workbook(
        [["key", "name"], *[[n, f"item {n}"] for n in range(13)], [None, "empty"], [123456, "last"]]
    )
    modified = BytesIO()
    with ZipFile(source) as original, ZipFile(modified, "w") as target:
        for entry in original.infolist():
            data = original.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                assert data.count(b"<v>123456</v>") == 1
                data = data.replace(b"<v>123456</v>", f"<v>{number}</v>".encode())
            target.writestr(entry, data)
    modified.seek(11)
    frame = read_excel(modified, normalize=False)
    assert frame["key"].iloc[:13].tolist() == list(range(13))
    assert pd.isna(frame["key"].iat[-2])
    assert int(frame["key"].iat[-1]) == number
    assert frame["name"].iat[-1] == "last"
    assert modified.tell() == 11 and not modified.closed
