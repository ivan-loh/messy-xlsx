"""Read a single worksheet without allocating workbook-wide cell objects."""

from collections.abc import Callable, Iterator
from contextlib import ExitStack, contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from typing import IO, Any
from xml.etree.ElementTree import ParseError
from xml.parsers import expat

from defusedxml.common import DefusedXmlException
from defusedxml.ElementTree import iterparse
from openpyxl.worksheet._reader import COL_TAG, DATA_TAG, MERGE_TAG, ROW_TAG, WorkSheetParser
from openpyxl.worksheet.merge import MergeCells
from openpyxl.xml.constants import MAX_COLUMN
from python_calamine import CalamineSheet, CalamineWorkbook

from messy_xlsx._ooxml import _MAX_GRID_CELLS, repaired_xml_stream, validate_worksheet
from messy_xlsx._source import _OOXML_SUFFIXES, SourceHandle
from messy_xlsx.cache import get_structure_cache
from messy_xlsx.exceptions import FormatError
from messy_xlsx.models import StructureInfo


@dataclass
class _BookRead:
    resources: ExitStack
    source: SourceHandle | None = None
    identity: tuple[int, ...] | None = None
    native: CalamineWorkbook | None = None
    single_sheet: bool = False

    def release(self) -> None:
        self.native = None
        self.resources.close()


_active_book: ContextVar[_BookRead | None] = ContextVar("_active_book", default=None)


@contextmanager
def share_workbook(
    *, enabled: bool = True, initializing: bool = False, source: SourceHandle | None = None
) -> Iterator[None]:
    """Share the native archive and string table for one operation on a path."""
    # A convenience function already owns the enclosing read. Standalone
    # construction shares only listing and validation, then releases the file.
    active = _active_book.get()
    if (
        initializing
        and enabled
        and active is not None
        and (active.source is None or (source is not None and active.source is source))
    ):
        assigned = active.source is None and source is not None
        if assigned:
            active.source = source
        try:
            yield
        except BaseException:
            if assigned:
                active.source = None
            raise
        return
    with ExitStack() as resources:
        token = _active_book.set(_BookRead(resources, source=source) if enabled else None)
        try:
            yield
        finally:
            _active_book.reset(token)


@contextmanager
def native_workbook(
    source: SourceHandle, loader: Callable[..., CalamineWorkbook] | None = None
) -> Iterator[CalamineWorkbook]:
    """Bind reuse to a single handle, never to a filename or a caller's stream."""
    if source.closed:
        raise ValueError("Workbook is closed")
    book = _active_book.get()
    path = source.path
    if (
        book is None
        or (book.source is not None and book.source is not source)
        or path is None
        or path.suffix.lower() not in _OOXML_SUFFIXES
    ):
        open_book = loader or CalamineWorkbook.from_object
        with source.open_backend(ooxml=True) as backend, open_book(backend) as workbook:
            yield workbook
        return

    stat = path.stat()
    identity = (stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns)
    if book.native is None or book.identity != identity:
        book.release()
        opened = book.resources.enter_context(CalamineWorkbook.from_object(path))
        book.source = source
        book.identity = identity
        book.native = opened
        book.single_sheet = len(opened.sheet_names) == 1
    yield book.native


def release_single_sheet_book(source: SourceHandle) -> None:
    """Drop the native string table when no other sheets can need it."""
    book = _active_book.get()
    if book is not None and book.source is source and book.single_sheet:
        book.release()


@dataclass
class _SheetRead:
    source: SourceHandle
    name: str
    tables: bool = False
    native_tables: bool = True
    native_safe: bool = False
    date_styles: bool = False
    decoded: CalamineSheet | None = None
    layout: StructureInfo | None = None
    records: Iterator[list[Any]] | None = None
    last_row: int = 0


# The analyzer and registry have independent public entry points. Scope their
# optional handoff to one parse without retaining a worksheet on a workbook,
# a caller-owned stream or the shared structure cache.
_active_read: ContextVar[_SheetRead | None] = ContextVar("_active_read", default=None)


def active_worksheet(source: SourceHandle, sheet: str | None) -> _SheetRead | None:
    pending = _active_read.get()
    if pending is not None and pending.source is source and pending.name == sheet:
        return pending
    return None


def mark_worksheet_validated(source: SourceHandle, sheet: str, layout: StructureInfo) -> None:
    """A completed analysis or matching structure cache hit verified this sheet."""
    if pending := active_worksheet(source, sheet):
        pending.layout = layout
        if pending.tables and (
            layout.merged_ranges
            or layout.hidden_rows
            or layout.hidden_columns
            or not pending.native_tables
        ):
            pending.decoded = None


@contextmanager
def share_worksheet(source: SourceHandle, name: str, *, tables: bool = False) -> Iterator[None]:
    """Reuse one decoded native sheet from analysis until its first data read."""
    pending = _SheetRead(source, name, tables=tables)
    token = _active_read.set(pending)
    try:
        yield
    finally:
        pending.records = None
        pending.decoded = None
        _active_read.reset(token)


def _verify_calamine_bounds(
    source: SourceHandle, sheet: str | None, pending: _SheetRead | None
) -> None:
    """Validate worksheet XML & cell bounds before Calamine materializes a dense grid."""
    layout = pending.layout if pending is not None else None
    if layout is None and source.path is not None and sheet:
        layout = get_structure_cache().get(source.path, sheet)
    if layout is not None:
        span = (layout.data_end_row - layout.data_start_row + 1) * (
            layout.data_end_col - layout.data_start_col + 1
        )
        if span > _MAX_GRID_CELLS:
            raise FormatError(
                f"Worksheet cell span ({span}) exceeds grid limit ({_MAX_GRID_CELLS})",
                file_path=source.description,
                detected_format="xlsx",
            )
    native_verified = pending is not None and (pending.native_safe or pending.decoded is not None)
    if not native_verified:
        validate_worksheet(source, sheet)


@contextmanager
def calamine_sheet(
    source: SourceHandle, sheet: str | None, *, analyzing: bool = False
) -> Iterator[CalamineSheet]:
    """Borrow a raw-value view while the underlying path or stream is still open."""
    pending = active_worksheet(source, sheet)
    decoded: CalamineSheet | None = None
    if not analyzing:
        _verify_calamine_bounds(source, sheet, pending)
        if pending is not None and pending.decoded is not None:
            decoded, pending.decoded = pending.decoded, None
    if decoded is None:
        with native_workbook(source) as workbook:
            decoded = workbook.get_sheet_by_name(sheet) if sheet else workbook.get_sheet_by_index(0)
        # A decoded sheet owns its range. Release shared strings before building
        # the DataFrame when there are no other sheets to read.
        release_single_sheet_book(source)
    try:
        yield decoded
    except BaseException as exc:
        # PyO3 exposes no importable exception class for a Rust panic. Native
        # date conversion can overflow while iterating an already opened sheet.
        # Retry through the XML reader and let process-control exceptions pass.
        if (type(exc).__module__, type(exc).__name__) != ("pyo3_runtime", "PanicException"):
            raise
        raise ValueError("Native cell conversion failed") from exc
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
        except DefusedXmlException as exc:
            raise FormatError(f"Invalid worksheet XML: {exc}", detected_format="xlsx") from exc
        except ParseError:
            # XML repair only changes the rejected tag. Preserve completed
            # rows and their shared formula state when resuming the stream.
            try:
                with repaired_xml_stream(self.source) as clean:
                    yield from self._rows(clean, skip=emitted)
            except (DefusedXmlException, ParseError, expat.ExpatError, ValueError) as exc:
                raise FormatError(f"Invalid worksheet XML: {exc}", detected_format="xlsx") from exc

    def parse_row(self, row: Any) -> tuple[int, list[dict[str, Any]]]:
        """Honor explicit <c r> row numbers when <row> omits the optional r attribute."""
        has_r = "r" in row.attrib
        has_dim_attrs = any(k not in ("r", "spans") and not k.startswith("{") for k in row.attrib)
        row_idx, cells = super().parse_row(row)
        if not has_r and cells and cells[0].get("row") is not None:
            actual_row = int(cells[0]["row"])
            if actual_row != row_idx:
                if has_dim_attrs:
                    attrs = self.row_dimensions.pop(str(row_idx), None)
                    if attrs is not None:
                        self.row_dimensions[str(actual_row)] = attrs
                self.row_counter = actual_row
                return actual_row, cells
        return row_idx, cells

    def _rows(self, source: IO[bytes], skip: int = 0) -> Iterator[tuple[int, list[dict[str, Any]]]]:
        # WorkSheetParser.parse also deserializes filters, sort orders and
        # views. An unsupported display option must not invalidate the data.
        sheet_data = None
        for event, element in iterparse(source, events=("start", "end"), forbid_dtd=True):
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
            columns.update(range(max(1, int(attrs["min"])), min(int(attrs["max"]), MAX_COLUMN) + 1))
    return rows, columns


def merged_ranges(parser: Any) -> list[tuple[int, int, int, int]]:
    """Return one-based start row, start column, end row and end column tuples."""
    if parser.merged_cells is None:
        return []
    return [
        (cell.min_row, cell.min_col, cell.max_row, cell.max_col)
        for cell in parser.merged_cells.mergeCell
    ]
