"""Small OOXML metadata readers independent of Excel's display and print settings."""

from __future__ import annotations

import re
from collections.abc import Callable, Iterable
from io import BytesIO
from typing import IO, TypeVar
from xml.etree import ElementTree
from xml.parsers import expat
from zipfile import ZipFile

from openpyxl.packaging.relationship import get_dependents
from openpyxl.xml.constants import REL_NS, SHEET_MAIN_NS

from messy_xlsx._source import SourceHandle, SourceInput

_T = TypeVar("_T")
_ATTRIBUTE = re.compile(rb"""\s+([\w:.-]+)\s*=\s*(["'])(.*?)\2""", re.DOTALL)
_TAG = re.compile(rb"<(?:[\w.-]+:)?(sheetView|pageSetup|sheet|c)(?=[\s/>])")
# Only retry malformed, bounded XML parts. Normal reads are always streamed.
_MAX_REPAIR_BYTES = 8 * 1024 * 1024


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


def read_xml_part(archive: ZipFile, target: str, read: Callable[[IO[bytes]], _T]) -> _T:
    """Stream an XML part, retrying recoverable producer defects without editing the file."""
    try:
        with archive.open(target) as xml:
            return read(xml)
    except (expat.ExpatError, ElementTree.ParseError):
        if archive.getinfo(target).file_size > _MAX_REPAIR_BYTES:
            raise
        with BytesIO(_repaired_xml(archive.read(target))) as clean:
            return read(clean)


def worksheet_paths(archive: ZipFile) -> dict[str, str]:
    """Resolve the workbook's own sheet relationships, including absolute targets."""
    root = read_xml_part(
        archive, "xl/workbook.xml", lambda stream: ElementTree.parse(stream).getroot()
    )
    relations = get_dependents(archive, "xl/_rels/workbook.xml.rels")
    targets = {rel.Id: rel.target for rel in relations if rel.TargetMode != "External"}
    return {
        node.attrib["name"]: targets[rel_id]
        for node in root.findall("./{*}sheets/{*}sheet")
        if (rel_id := node.get(f"{{{REL_NS}}}id")) in targets
    }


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
