"""Read a single worksheet without allocating workbook-wide cell objects."""

from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from typing import Any

from openpyxl.worksheet._reader import COL_TAG, DATA_TAG, MERGE_TAG, ROW_TAG, WorkSheetParser
from openpyxl.worksheet.merge import MergeCells
from openpyxl.xml.constants import MAX_COLUMN
from openpyxl.xml.functions import iterparse
from python_calamine import CalamineSheet, CalamineWorkbook

from messy_xlsx._source import SourceHandle


@dataclass
class _SheetRead:
    source: SourceHandle
    name: str
    decoded: CalamineSheet | None = None


# The analyzer and registry have independent public entry points. Scope their
# optional handoff to one parse without retaining a worksheet on a workbook,
# a caller-owned stream or the shared structure cache.
_active_read: ContextVar[_SheetRead | None] = ContextVar("_active_read", default=None)


@contextmanager
def share_worksheet(source: SourceHandle, name: str) -> Iterator[None]:
    """Reuse one decoded native sheet from analysis until its first data read."""
    pending = _SheetRead(source, name)
    token = _active_read.set(pending)
    try:
        yield
    finally:
        pending.decoded = None
        _active_read.reset(token)


@contextmanager
def calamine_sheet(
    source: SourceHandle, sheet: str | None, *, analyzing: bool = False
) -> Iterator[CalamineSheet]:
    """Borrow a raw-value view while the underlying path or stream is still open."""
    pending = _active_read.get()
    if pending is not None and (pending.source is not source or pending.name != sheet):
        pending = None
    if not analyzing and pending is not None and pending.decoded is not None:
        decoded, pending.decoded = pending.decoded, None
        yield decoded
        return
    with source.open_backend() as backend, CalamineWorkbook.from_object(backend) as workbook:
        decoded = workbook.get_sheet_by_name(sheet) if sheet else workbook.get_sheet_by_index(0)
        yield decoded
    if analyzing and pending is not None:
        # CalamineSheet owns the cell range and merges independently of the
        # file. The backend and stream borrow have already been released.
        pending.decoded = decoded


class _WorksheetParser(WorkSheetParser):
    """Decode cells and their physical layout without applying Excel UI settings."""

    def parse(self) -> Iterator[tuple[int, list[dict[str, Any]]]]:
        # WorkSheetParser.parse also deserializes filters, sort orders and
        # views. An unsupported display option must not invalidate the data.
        sheet_data = None
        for event, element in iterparse(self.source, events=("start", "end")):
            if event == "start":
                if element.tag == DATA_TAG:
                    sheet_data = element
                continue
            if element.tag == ROW_TAG and sheet_data is not None:
                row = self.parse_row(element)
                # Clearing only the row leaves one empty node per row alive
                # until the end of sheetData on tall worksheets.
                element.clear()
                sheet_data.clear()
                yield row
            elif element.tag == DATA_TAG:
                sheet_data = None
            elif element.tag == COL_TAG:
                self.parse_column_dimensions(element)
                element.clear()
            elif element.tag == MERGE_TAG:
                self.merged_cells = MergeCells.from_tree(element)
                element.clear()


@contextmanager
def worksheet_parser(ws: Any) -> Iterator[_WorksheetParser]:
    """Expose openpyxl's row parser so its discarded layout metadata can be reused.

    ReadOnlyWorksheet.iter_rows does not expose merge or visibility information.
    Keep the openpyxl internals needed for an equivalent streaming read here.
    """
    wb = ws.parent
    with ws._get_source() as source:
        yield _WorksheetParser(
            source,
            ws._shared_strings,
            data_only=wb.data_only,
            epoch=wb.epoch,
            date_formats=wb._date_formats,
            timedelta_formats=wb._timedelta_formats,
        )


def hidden_dimensions(parser: Any) -> tuple[set[int], set[int]]:
    """Return one-based hidden row and column indices, including grouped columns."""
    rows = {
        int(index)
        for index, attrs in parser.row_dimensions.items()
        if attrs.get("hidden") in {"1", "true", "True"}
    }
    columns: set[int] = set()
    for attrs in parser.column_dimensions.values():
        if attrs.get("hidden") in {"1", "true", "True"}:
            columns.update(range(int(attrs["min"]), min(int(attrs["max"]), MAX_COLUMN) + 1))
    return rows, columns


def merged_ranges(parser: Any) -> list[tuple[int, int, int, int]]:
    """Return one-based start row, start column, end row and end column tuples."""
    if parser.merged_cells is None:
        return []
    return [
        (cell.min_row, cell.min_col, cell.max_row, cell.max_col)
        for cell in parser.merged_cells.mergeCell
    ]
