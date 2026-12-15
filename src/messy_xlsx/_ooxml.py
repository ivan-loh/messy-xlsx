"""Small OOXML metadata readers independent of Excel's display and print settings."""

from __future__ import annotations

import re
from collections.abc import Callable, Iterable
from io import BytesIO
from typing import IO, Any, TypeVar
from xml.parsers import expat
from zipfile import BadZipFile, ZipFile, ZipInfo
from zlib import error as ZlibError

from defusedxml import ElementTree
from openpyxl.packaging.relationship import get_dependents, get_rels_path
from openpyxl.xml.constants import REL_NS, SHEET_MAIN_NS

from messy_xlsx._source import SourceHandle, SourceInput, describe_source
from messy_xlsx.exceptions import FileError, FormatError

_T = TypeVar("_T")
_ATTRIBUTE = re.compile(rb"""\s+([\w:.-]+)\s*=\s*(["'])(.*?)\2""", re.DOTALL)
_TAG = re.compile(rb"<(?:[\w.-]+:)?(sheetView|pageSetup|sheet|c)(?=[\s/>])")
# Only retry malformed, bounded XML parts. Normal reads are always streamed.
_MAX_REPAIR_BYTES = 8 * 1024 * 1024
_INVALID_PART = (
    BadZipFile,
    EOFError,
    ZlibError,
    KeyError,
    TypeError,
    ValueError,
    SyntaxError,
    expat.ExpatError,
)


def _repair_tag(data: bytes, offset: int) -> bytes | None:
    """Discard broken UI attributes, or an unambiguous duplicate on a data tag."""
    start = data.rfind(b"<", 0, offset + 1)
    stop = data.find(b">", offset)
    tag = _TAG.match(data, start) if start >= 0 else None
    if not tag or stop < 0 or b"<" in data[start + 1 : stop]:
        return None
    if tag[1] == b"sheetView":
        # A broken or missing self-close can also invalidate the child
        # selections. Ignore the view subtree only, never the sheet data.
        prefix = data[start + 1 : tag.start(1)]
        parent = prefix + b"sheetViews"
        left = data.rfind(b"<" + parent, 0, start)
        close = b"</" + parent + b">"
        right = data.find(close, stop)
        # Some exporters insert an attribute inside the plural opening
        # tag itself. A valid closing tag still bounds the UI subtree.
        if left < 0:
            left = start
        if right >= 0 and right < data.find(b"<" + prefix + b"sheetData"):
            return data[:left] + data[right + len(close) :]
    if tag[1] in (b"sheetView", b"pageSetup"):
        return data[: tag.end()] + (b"/" if data[stop - 1 : stop] == b"/" else b"") + data[stop:]
    seen: dict[bytes, bytes] = {}
    for attr in _ATTRIBUTE.finditer(data, tag.end(), stop):
        name, value = attr[1], attr[3]
        if attr.start(1) == offset and name in seen:
            # Sheet visibility does not change the sheet list or cell visibility.
            # Conflicting cell types, styles or coordinates are never guessed.
            if seen[name] == value or (tag[1] == b"sheet" and name == b"state"):
                return data[: attr.start()] + data[attr.end() :]
            return None
        seen[name] = value
    return None


def _repaired_xml(data: bytes) -> bytes:
    """Fix only the exact tag rejected by the XML parser and revalidate the result."""
    for _ in range(16):
        parser = expat.ParserCreate(namespace_separator="}")
        try:
            parser.Parse(data, True)
        except expat.ExpatError:
            fixed = _repair_tag(data, parser.ErrorByteIndex)
            if fixed is None or fixed == data:
                raise
            data = fixed
        else:
            return data
    raise ValueError("Too many malformed XML attributes")


def repaired_xml_stream(stream: IO[bytes]) -> BytesIO:
    """Retry only a rejected, bounded part, leaving the original archive intact."""
    stream.seek(0)
    data = stream.read(_MAX_REPAIR_BYTES + 1)
    if len(data) > _MAX_REPAIR_BYTES:
        raise ValueError("Malformed XML part exceeds the repair limit")
    return BytesIO(_repaired_xml(data))


class WorkbookXMLRepair:
    """Supply repaired workbook metadata on retry without copying the ZIP or its sheets."""

    def __init__(self, archive: ZipFile) -> None:
        self._archive = archive

    def __getattr__(self, name: str) -> Any:
        return getattr(self._archive, name)

    def read(self, name: str | ZipInfo, pwd: bytes | None = None) -> bytes:
        if name != "xl/workbook.xml":
            return self._archive.read(name, pwd)
        with self._archive.open(name, pwd=pwd) as xml, repaired_xml_stream(xml) as clean:
            data = clean.getvalue()
        ElementTree.fromstring(data, forbid_dtd=True)
        return data


def read_xml_part(archive: ZipFile, target: str, read: Callable[[IO[bytes]], _T]) -> _T:
    """Stream an XML part, retrying recoverable producer defects without editing the file."""
    with archive.open(target) as xml:
        try:
            return read(xml)
        except (expat.ExpatError, ElementTree.ParseError):
            if archive.getinfo(target).file_size > _MAX_REPAIR_BYTES:
                raise
            with repaired_xml_stream(xml) as clean:
                return read(clean)


def has_pivot_table(archive: ZipFile, sheet_path: str) -> bool:
    """Check for a linked pivot definition without loading the pivot cache."""
    rels = get_rels_path(sheet_path)
    if rels not in archive.NameToInfo:
        return False
    try:
        return any(
            rel.Type == f"{REL_NS}/pivotTable"
            and rel.TargetMode != "External"
            and rel.target in archive.NameToInfo
            for rel in get_dependents(archive, rels)
        )
    except _INVALID_PART:
        # Optional relationship metadata need not prevent reading cell data.
        return False


def worksheet_paths(archive: ZipFile) -> dict[str, str]:
    """Resolve the workbook's own sheet relationships, including absolute targets."""
    root = read_xml_part(
        archive,
        "xl/workbook.xml",
        lambda stream: ElementTree.parse(stream, forbid_dtd=True).getroot(),
    )
    relations = get_dependents(archive, "xl/_rels/workbook.xml.rels")
    targets = {rel.Id: rel.target for rel in relations if rel.TargetMode != "External"}
    return {
        node.attrib["name"]: targets[rel_id]
        for node in root.findall("./{*}sheets/{*}sheet")
        if (rel_id := node.get(f"{{{REL_NS}}}id")) in targets
    }


def validate_worksheet(source: SourceHandle, sheet: str | None) -> None:
    """Check the selected XML before an unanalysed native read.

    Calamine accepts duplicate cell attributes and may use the last value,
    changing a numeric column into text. Expat validates without building a tree.
    """

    def validate(stream: IO[bytes]) -> None:
        expat.ParserCreate(namespace_separator="}").ParseFile(stream)

    try:
        with source.open_backend() as backend, ZipFile(backend) as archive:
            paths = worksheet_paths(archive)
            if not sheet:
                sheet = next(iter(paths), None)
            if sheet is None or sheet not in paths:
                raise FormatError(f"Sheet '{sheet}' not found", file_path=source.description)
            read_xml_part(archive, paths[sheet], validate)
    except _INVALID_PART as exc:
        raise FormatError(
            f"Invalid worksheet XML: {exc}", file_path=source.description, sheet=sheet
        ) from exc


def _count_cache_rows(stream: IO[bytes]) -> tuple[int, int]:
    """Count rows once per cache state, without retaining values or executing formulas."""
    ns = SHEET_MAIN_NS + "}"
    cell, formula, value, row = (ns + name for name in ("c", "f", "v", "row"))
    has_formula = in_value = has_value = False
    cached = missing = False
    rows_cached = rows_missing = 0

    def start(tag: str, attrs: dict[str, str]) -> None:
        nonlocal has_formula, has_value, in_value
        if tag == cell:
            has_formula = has_value = False
        elif tag == formula:
            has_formula = True
        elif tag == value and has_formula:
            in_value = True

    def text(data: str) -> None:
        nonlocal has_value
        has_value |= in_value and bool(data)

    def end(tag: str) -> None:
        nonlocal in_value, cached, missing, rows_cached, rows_missing
        if tag == value:
            in_value = False
        elif tag == cell and has_formula:
            cached |= has_value
            missing |= not has_value
        elif tag == row:
            rows_cached += cached
            rows_missing += missing
            cached = missing = False

    parser = expat.ParserCreate(namespace_separator="}")
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = text
    parser.ParseFile(stream)
    return rows_cached, rows_missing


def formula_cache_counts(
    file_path: SourceInput, sheets: Iterable[str] | None = None
) -> dict[str, tuple[int, int]]:
    """Return (rows with saved results, rows missing results) per selected XLSX sheet.

    A row containing both kinds of formula contributes to both counts. No
    formulas are evaluated. Results use workbook order and zero is a saved value.
    """
    selected = set(sheets) if sheets is not None else None
    try:
        with (
            SourceHandle(file_path) as handle,
            handle.open_backend() as source,
            ZipFile(source) as archive,
        ):
            return {
                name: read_xml_part(archive, target, _count_cache_rows)
                for name, target in worksheet_paths(archive).items()
                if selected is None or name in selected
            }
    except _INVALID_PART as exc:
        raise FormatError(
            f"Cannot read formula caches: {exc}", file_path=describe_source(file_path)
        ) from exc
    except OSError as exc:
        raise FileError(
            f"Cannot read formula caches: {exc}",
            file_path=describe_source(file_path),
            operation="read",
        ) from exc
