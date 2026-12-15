"""Detected tables must preserve the XML reader's millisecond rounding."""

from datetime import date, datetime, timedelta
from io import BytesIO

import openpyxl
import pytest

from messy_xlsx import read_excel_tables
from messy_xlsx.parsing import XLSXHandler, xlsx_handler

pytestmark = pytest.mark.contract


def _workbook(values):
    stream = BytesIO()
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Record", "Value"])
    for index, value in enumerate(values):
        sheet.append([f"entry-{index}", value])
    book.save(stream)
    book.close()
    stream.seek(6)
    return stream


@pytest.mark.parametrize(
    "value",
    [
        datetime(2024, 4, 10, 12, 34, 56, 3500),
        datetime(2024, 4, 10, 12, 34, 58, 999500),
        datetime(1906, 4, 10, 23, 59, 59, 999500),
        timedelta(hours=1, minutes=2, microseconds=500),
        timedelta(days=4, microseconds=-500),
    ],
    ids=["timestamp", "next-second", "next-day", "duration", "duration-next-day"],
)
@pytest.mark.parametrize("batched", [False, True])
def test_half_milliseconds_and_rollovers_match_saved_serials(value, batched, monkeypatch):
    # Leave multiple ordinary batches before the first ambiguous serial.
    stream = _workbook([None] * 12 + [value])
    reference = openpyxl.load_workbook(BytesIO(stream.getvalue()), data_only=True)
    expected = reference.active["B14"].value
    reference.close()
    if batched:
        monkeypatch.setattr(xlsx_handler, "_BATCH_CELLS", 8)
        monkeypatch.setattr(xlsx_handler, "_MIN_BATCH_ROWS", 2)
    (frame,) = read_excel_tables(stream)
    assert frame.shape == (13, 2)
    assert frame.iloc[:-1, 1].isna().all()
    assert frame.iloc[-1, 1] == expected
    assert not stream.closed and stream.tell() == 6


def test_whole_dates_keep_native_table_conversion(monkeypatch):
    stream = _workbook([date(2024, 2, 28), date(2024, 2, 29), date(2024, 3, 1)])

    def unexpected(*args, **kwargs):
        pytest.fail("whole Excel dates should not require a second read")

    monkeypatch.setattr(XLSXHandler, "_parse_openpyxl", unexpected)
    (frame,) = read_excel_tables(stream)
    assert frame.iloc[:, 1].tolist() == [
        datetime(2024, 2, 28),
        datetime(2024, 2, 29),
        datetime(2024, 3, 1),
    ]
