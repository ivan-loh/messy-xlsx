"""Read a single worksheet without allocating workbook-wide cell objects."""

from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from typing import IO, Any
from xml.etree.ElementTree import ParseError
from xml.parsers import expat

from openpyxl.worksheet._reader import COL_TAG, DATA_TAG, MERGE_TAG, ROW_TAG, WorkSheetParser
from openpyxl.worksheet.merge import MergeCells
from openpyxl.xml.constants import MAX_COLUMN
from openpyxl.xml.functions import iterparse
from python_calamine import CalamineSheet, CalamineWorkbook

from messy_xlsx._ooxml import repaired_xml_stream, validate_worksheet
from messy_xlsx._source import SourceHandle
from messy_xlsx.cache import get_structure_cache
from messy_xlsx.exceptions import FormatError


@dataclass
class _SheetRead:
    source: SourceHandle
    name: str
    decoded: CalamineSheet | None = None
    validated: bool = False


# The analyzer and registry have independent public entry points. Scope their
# optional handoff to one parse without retaining a worksheet on a workbook,
# a caller-owned stream or the shared structure cache.
_active_read: ContextVar[_SheetRead | None] = ContextVar("_active_read", default=None)


def mark_worksheet_validated(source: SourceHandle, sheet: str) -> None:
    """A completed analysis or matching structure cache hit verified this sheet."""
    pending = _active_read.get()
    if pending is not None and pending.source is source and pending.name == sheet:
        pending.validated = True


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
    if not analyzing:
        # A separate raw preview may follow analyze_excel for the same
        # file. The path cache also checks the current file identity.
        verified = pending is not None and pending.validated
        if not verified and source.path is not None and sheet:
            verified = get_structure_cache().get(source.path, sheet) is not None
        if not verified:
            validate_worksheet(source, sheet)
        if pending is not None and pending.decoded is not None:
            decoded, pending.decoded = pending.decoded, None
            yield decoded
            return
    with (
        source.open_backend(ooxml=True) as backend,
        CalamineWorkbook.from_object(backend) as workbook,
    ):
        decoded = workbook.get_sheet_by_name(sheet) if sheet else workbook.get_sheet_by_index(0)
        yield decoded
    if analyzing and pending is not None:
        # CalamineSheet owns the cell range and merges independently of the
        # file. The backend and stream borrow have already been released.
        pending.decoded = decoded


class _WorksheetParser(WorkSheetParser):
    """Decode cells and their physical layout without applying Excel UI settings."""

    def parse(self) -> Iterator[tuple[int, list[dict[str, Any]]]]:
        emitted = 0
        try:
            for row in self._rows(self.source):
                emitted += 1
                yield row
        except ParseError:
            # XML repair only changes the rejected tag. Preserve completed
            # rows and their shared formula state when resuming the stream.
            try:
                with repaired_xml_stream(self.source) as clean:
                    yield from self._rows(clean, skip=emitted)
            except (ParseError, expat.ExpatError, ValueError) as exc:
                raise FormatError(f"Invalid worksheet XML: {exc}", detected_format="xlsx") from exc

    def _rows(self, source: IO[bytes], skip: int = 0) -> Iterator[tuple[int, list[dict[str, Any]]]]:
        # WorkSheetParser.parse also deserializes filters, sort orders and
        # views. An unsupported display option must not invalidate the data.
        sheet_data = None
        for event, element in iterparse(source, events=("start", "end")):
            if event == "start":
                if element.tag == DATA_TAG:
                    sheet_data = element
                continue
            if element.tag == ROW_TAG and sheet_data is not None:
                row = None if skip else self.parse_row(element)
                # Clearing only the row leaves one empty node per row alive
                # until the end of sheetData on tall worksheets.
                element.clear()
                sheet_data.clear()
                if row is not None:
                    yield row
                else:
                    skip -= 1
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
