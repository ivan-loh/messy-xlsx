"""Project a bounded worksheet window without constructing unrelated cell objects."""

import re
from collections.abc import Callable, Iterator
from contextlib import closing, contextmanager
from typing import IO, Any, Literal
from xml.etree.ElementTree import Element, TreeBuilder
from xml.parsers import expat
from zipfile import BadZipFile

from openpyxl.cell.text import Text
from openpyxl.styles.stylesheet import apply_stylesheet
from openpyxl.utils import coordinate_to_tuple
from openpyxl.utils.datetime import CALENDAR_MAC_1904, from_ISO8601
from openpyxl.worksheet._reader import WorkSheetParser, _cast_number
from openpyxl.xml.constants import SHARED_STRINGS, SHEET_MAIN_NS

from messy_xlsx._excel_reader import WorkbookReader
from messy_xlsx._ooxml import _MAX_GRID_CELLS, safe_expat_parser
from messy_xlsx._source import BackendSource, SourceHandle

_NS = SHEET_MAIN_NS + "}"
_VALUE = _NS + "v"
_CELL_ADDRESS = re.compile(r"[A-Za-z]{1,3}[0-9]{1,7}")
_SPECIAL_TEXT = re.compile(rb"<(?:[\w.-]+:)?t(?:\s|/|>[\s<])")
_ESCAPE = re.compile(rb"_x[0-9A-Fa-f]{4}_")
_ROW, _COL, _CELL, _MERGES, _STRING = (
    _NS + name for name in ("row", "col", "c", "mergeCells", "si")
)


class _SharedIndex(int):
    """A reference to resolve only after the worksheet has been scanned."""


def requires_xml_text(block: bytes) -> bool:
    """Keep escapes, empty strings and literal whitespace as the XML reader sees them."""
    return (b"_x" in block and _ESCAPE.search(block) is not None) or (
        (b"<t" in block or b":t" in block) and _SPECIAL_TEXT.search(block) is not None
    )


class _StringRefs:
    def __init__(self) -> None:
        self.needed: set[int] = set()
        self.highest = -1

    def __getitem__(self, index: int) -> _SharedIndex:
        self.needed.add(index)
        return _SharedIndex(index)


def _qualified(name: str) -> str:
    return "{" + name if "}" in name else name


class _Projection:
    """Build one selected XML subtree at a time, validating through EOF."""

    def __init__(
        self, select: Callable[[str, dict[str, str]], bool], consume: Callable[[Element], None]
    ):
        self.select = select
        self.consume = consume
        self.parser = safe_expat_parser()
        self.depth = 0

    def parse(self, xml: IO[bytes]) -> None:
        parser = self.parser
        parser.StartElementHandler = self._start
        try:
            parser.ParseFile(xml)
        finally:
            # Drop bound callbacks and their buffers even after an early fallback.
            parser.StartElementHandler = None
            parser.EndElementHandler = None
            parser.CharacterDataHandler = None

    def _start(self, tag: str, attrs: dict[str, str]) -> None:
        if self.select(tag, attrs):
            self.builder = TreeBuilder()
            self.parser.StartElementHandler = self._capture
            self.parser.EndElementHandler = self._end
            self.parser.CharacterDataHandler = self.builder.data
            self._capture(tag, attrs)

    def _capture(self, tag: str, attrs: dict[str, str]) -> None:
        self.depth += 1
        self.builder.start(_qualified(tag), {_qualified(k): v for k, v in attrs.items()})

    def _end(self, tag: str) -> None:
        self.builder.end(_qualified(tag))
        self.depth -= 1
        if not self.depth:
            self.consume(self.builder.close())
            self.parser.StartElementHandler = self._start
            self.parser.EndElementHandler = None
            self.parser.CharacterDataHandler = None


class _WindowProjection(_Projection):
    """Check scalar encodings even outside the requested window.

    A bad value in a later row used to fail the entire read. Keep that
    diagnostic without creating a cell or retaining its contents.
    """

    def __init__(
        self,
        select: Callable[[str, dict[str, str]], bool],
        consume: Callable[[Element], None],
        refs: _StringRefs,
    ):
        super().__init__(select, consume)
        self.refs = refs
        self.kind = ""
        self.parts: list[str] = []

    def _start(self, tag: str, attrs: dict[str, str]) -> None:
        if tag == _VALUE:
            if self.kind in ("n", "s", "b", "d"):
                self.parser.CharacterDataHandler = self.parts.append
                self.parser.EndElementHandler = self._end_value
            return
        if tag == _CELL:
            self.kind = attrs.get("t", "n")
            if "s" in attrs:
                int(attrs["s"])
        super()._start(tag, attrs)

    def _end_value(self, tag: str) -> None:
        self.parser.CharacterDataHandler = self.parser.EndElementHandler = None
        text = "".join(self.parts)
        self.parts.clear()
        if not text:
            return
        if self.kind == "n":
            _cast_number(text)
        elif self.kind == "b":
            int(text)
        elif self.kind == "d":
            from_ISO8601(text)
        else:
            index = int(text)
            if index < 0:
                raise ValueError("Invalid shared string index")
            if index > self.refs.highest:
                self.refs.highest = index


def _resolve_strings(reader: WorkbookReader, refs: _StringRefs, rows: list[list[Any]]) -> None:
    part = reader.package.find(SHARED_STRINGS)
    if part is None and not refs.needed and refs.highest < 0:
        return
    if part is None:
        raise ValueError("Missing shared strings")
    index = -1
    values: dict[int, str] = {}

    def select(tag: str, attrs: dict[str, str]) -> bool:
        nonlocal index
        if tag != _STRING:
            return False
        index += 1
        return index in refs.needed

    def consume(node: Element) -> None:
        values[index] = Text.from_tree(node).content.replace("x005F_", "")

    with reader.archive.open(part.PartName[1:]) as xml:
        _Projection(select, consume).parse(xml)
    if index < refs.highest:
        raise ValueError("Missing shared string entry")
    for row in rows:
        for i, value in enumerate(row):
            if isinstance(value, _SharedIndex):
                row[i] = values[value]


def _resolve_cell_coords(
    address: str | None,
    row: int,
    col: int,
    row_has_r: bool,
    top: int,
    bottom: int,
) -> tuple[int, int, bool, bool]:
    """Resolve (row, col, row_has_r, in_row_band) for a `<c>` element."""
    if not row_has_r and address:
        if not _CELL_ADDRESS.fullmatch(address):
            raise ValueError("Unexpected cell coordinate")
        cell_row, cell_col = coordinate_to_tuple(address.upper())
        if cell_row < row:
            raise ValueError("Unordered rows")
        return cell_row, cell_col, True, top <= cell_row <= bottom
    if not top <= row <= bottom:
        # Check spelling without converting every skipped coordinate.
        # Leave unconventional addresses to the complete XML reader.
        if address and not _CELL_ADDRESS.fullmatch(address):
            raise ValueError("Unexpected cell coordinate")
        return row, col, row_has_r, False
    next_col = coordinate_to_tuple(address.upper())[1] if address else col + 1
    return row, next_col, row_has_r, True


def _read_cells(
    reader: WorkbookReader, target: str, bounds: tuple[int, int, int, int]
) -> list[list[Any]]:
    left, top, right, bottom = bounds
    if (right - left + 1) * (bottom - top + 1) > _MAX_GRID_CELLS:
        raise ValueError("Requested window exceeds grid limit")
    rows: list[list[Any]] = [[None] * (right - left + 1) for _ in range(top, bottom + 1)]
    refs = _StringRefs()
    wb = reader.wb
    parser = WorkSheetParser(
        None,
        refs,
        data_only=True,
        epoch=wb.epoch,
        date_formats=wb._date_formats,
        timedelta_formats=wb._timedelta_formats,
    )
    row = col = 0
    row_has_r = True

    def select(tag: str, attrs: dict[str, str]) -> bool:
        nonlocal row, col, row_has_r
        if tag == _CELL:
            row, col, row_has_r, in_band = _resolve_cell_coords(
                attrs.get("r"), row, col, row_has_r, top, bottom
            )
            return in_band and left <= col <= right
        if tag == _ROW:
            row_has_r = "r" in attrs
            number = int(attrs["r"]) if row_has_r else row + 1
            if number <= row:
                raise ValueError("Unordered rows")
            row, col = number, 0
        if tag == _MERGES or (tag in (_ROW, _COL) and "hidden" in attrs):
            raise ValueError("Layout requires the full worksheet reader")
        return False

    def consume(node: Element) -> None:
        parser.row_counter, parser.col_counter = row, col - 1
        cell = parser.parse_cell(node)
        target_row = cell["row"]
        if top <= target_row <= bottom:
            rows[target_row - top][cell["column"] - left] = (
                None if cell["data_type"] == "e" else cell["value"]
            )

    with reader.archive.open(target) as xml:
        _WindowProjection(select, consume, refs).parse(xml)
    _resolve_strings(reader, refs, rows)
    return rows


_FALLBACK = (
    ValueError,
    KeyError,
    IndexError,
    TypeError,
    OverflowError,
    BadZipFile,
    SyntaxError,
    expat.ExpatError,
    OSError,
)


@contextmanager
def _metadata(backend: BackendSource) -> Iterator[WorkbookReader]:
    """Use the same package, workbook and style parsing as the range reader."""
    reader = WorkbookReader(backend, read_only=True, data_only=True, keep_links=False)
    with closing(reader.archive):
        reader.read_manifest()
        reader.read_workbook()
        reader.read_properties()
        reader.read_custom()
        reader.read_theme()
        apply_stylesheet(reader.archive, reader.wb)
        yield reader


def native_table_mode(source: SourceHandle) -> Literal["plain", "dates"] | None:
    """Check package eligibility and whether raw numbers could be date serials."""
    with source.open_backend(ooxml=True) as backend:
        try:
            with _metadata(backend) as reader:
                # Negative serials in a 1904 workbook may be converted to
                # times by the native reader, losing their calendar dates.
                if reader.wb.epoch == CALENDAR_MAC_1904:
                    return None
                mode: Literal["plain", "dates"] = "dates" if reader.wb._date_formats else "plain"
                part = reader.package.find(SHARED_STRINGS)
                if part is None:
                    return mode
                validator = safe_expat_parser()
                with reader.archive.open(part.PartName[1:]) as xml:
                    carry = b""
                    while block := xml.read(65536):
                        chunk = carry + block
                        if requires_xml_text(chunk):
                            return None
                        carry = chunk[-16:]
                        validator.Parse(block, False)
                    validator.Parse(b"", True)
                return mode
        except _FALLBACK:
            return None


def read_window(
    source: SourceHandle, sheet: str, bounds: tuple[int, int, int, int]
) -> list[list[Any]] | None:
    """Load workbook metadata without asking openpyxl to size every sheet.

    Let the regular reader handle irregular layouts, XML repairs and diagnostics.
    """
    with source.open_backend(ooxml=True) as backend:
        try:
            with _metadata(backend) as reader:
                for entry, rel in reader.parser.find_sheets():
                    if entry.name == sheet and rel.Type.endswith("/worksheet"):
                        return _read_cells(reader, rel.target, bounds)
        except _FALLBACK:
            return None
    return None
