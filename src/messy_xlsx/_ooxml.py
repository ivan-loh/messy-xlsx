"""Small OOXML metadata readers independent of Excel's display and print settings."""

from __future__ import annotations

import math
import re
from collections.abc import Callable, Iterable
from io import BytesIO
from posixpath import dirname, join, normpath
from typing import IO, Any, Literal, NoReturn, TypeVar
from xml.parsers import expat
from zipfile import BadZipFile, ZipFile, ZipInfo
from zlib import error as ZlibError

from defusedxml import ElementTree
from openpyxl.packaging.relationship import get_rels_path
from openpyxl.utils import coordinate_to_tuple, range_boundaries
from openpyxl.xml.constants import PKG_REL_NS, REL_NS, SHEET_MAIN_NS

from messy_xlsx._source import SourceHandle, SourceInput, describe_source
from messy_xlsx.exceptions import FileError, FormatError

_T = TypeVar("_T")
_TAG = re.compile(rb"<(?:[\w.-]+:)?(sheetView|pageSetup|sheet|c)(?=[\s/>])")
_DTD_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
_ROOT_TAG_RE = re.compile(rb"<[A-Za-z_:]")
_XML_WS = frozenset(b" \t\r\n")
_ATTR_NAME_BYTE = frozenset(b"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_:.-")
# Only retry malformed, bounded XML parts. Normal reads are always streamed.
_MAX_REPAIR_BYTES = 8 * 1024 * 1024
# Hard safety cap against sparse-coordinate and full-sheet-merge OOM bombs.
_MAX_GRID_CELLS = 25_000_000
_INVALID_PART = (
    BadZipFile,
    EOFError,
    ZlibError,
    KeyError,
    TypeError,
    ValueError,
    OverflowError,
    SyntaxError,
    expat.ExpatError,
)


def _forbid_xml_dtd(*_args: Any) -> NoReturn:
    raise ValueError("XML DTD and entity declarations are forbidden")


def _reject_prolog_dtd(data: bytes) -> None:
    """Reject XML DTD/entity declarations appearing before the document root element."""
    sample = data[:65536]
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            sample = sample.decode("utf-16", errors="ignore").encode("utf-8")
        except UnicodeError:
            pass
    root_match = _ROOT_TAG_RE.search(sample)
    prolog = sample[: root_match.start()] if root_match else sample
    if _DTD_RE.search(prolog):
        _forbid_xml_dtd()


class _ForbidDtdStream:
    """Streaming wrapper that rejects XML prolog DTDs without buffering full worksheets."""

    def __init__(self, stream: IO[bytes]) -> None:
        self._stream = stream
        self._checked = False
        self._prefix = b""
        self._offset = 0

    def _check_prolog(self) -> None:
        if self._checked:
            return
        self._checked = True
        chunks: list[bytes] = []
        total = 0
        while total < 65536:
            chunk = self._stream.read(min(8192, 65536 - total))
            if not chunk:
                break
            chunks.append(chunk)
            total += len(chunk)
            joined = b"".join(chunks)
            if _ROOT_TAG_RE.search(joined) or _DTD_RE.search(joined):
                _reject_prolog_dtd(joined)
                self._prefix = joined
                return
        self._prefix = b"".join(chunks)
        _reject_prolog_dtd(self._prefix)

    def read(self, size: int = -1) -> bytes:
        self._check_prolog()
        if self._offset < len(self._prefix):
            if size is None or size < 0:
                head = self._prefix[self._offset :]
                self._offset = len(self._prefix)
                return head + self._stream.read()
            end = min(len(self._prefix), self._offset + size)
            head = self._prefix[self._offset : end]
            self._offset = end
            remaining = size - len(head)
            if remaining > 0:
                return head + self._stream.read(remaining)
            return head
        return self._stream.read() if (size is None or size < 0) else self._stream.read(size)

    def readline(self, size: int = -1) -> bytes:
        self._check_prolog()
        if self._offset < len(self._prefix):
            nl = self._prefix.find(b"\n", self._offset)
            if nl >= 0:
                end = nl + 1 if size < 0 else min(nl + 1, self._offset + size)
                out = self._prefix[self._offset : end]
                self._offset = end
                return out
            head = self._prefix[self._offset :]
            self._offset = len(self._prefix)
            if size >= 0 and len(head) >= size:
                self._prefix = head[size:]
                self._offset = 0
                return head[:size]
            rest_size = -1 if size < 0 else size - len(head)
            return head + self._stream.readline(rest_size)
        return self._stream.readline(size)

    def close(self) -> None:
        self._stream.close()

    def __enter__(self) -> _ForbidDtdStream:
        return self

    def __exit__(self, *args: Any) -> None:
        self.close()

    def __getattr__(self, name: str) -> Any:
        return getattr(self._stream, name)


class SafeZipArchive:
    """ZipFile proxy enforcing counting-stream caps on reads and DTD rejection on XML parts."""

    def __init__(self, archive: ZipFile) -> None:
        self._archive = archive

    @staticmethod
    def _is_xml_name(name: str | ZipInfo) -> bool:
        filename = name.filename if isinstance(name, ZipInfo) else name
        return filename.lower().endswith((".xml", ".rels"))

    def read(self, name: str | ZipInfo, pwd: bytes | None = None) -> bytes:
        data = read_bounded_part(self._archive, name, max_bytes=_MAX_REPAIR_BYTES, pwd=pwd)
        if self._is_xml_name(name):
            _reject_prolog_dtd(data)
        return data

    def open(
        self, name: str | ZipInfo, mode: Literal["r", "w"] = "r", pwd: bytes | None = None
    ) -> Any:
        stream = self._archive.open(name, mode=mode, pwd=pwd)
        if mode == "r" and self._is_xml_name(name):
            return _ForbidDtdStream(stream)
        return stream

    def __getattr__(self, name: str) -> Any:
        return getattr(self._archive, name)


def safe_expat_parser() -> expat.XMLParserType:
    """Create a namespace-aware Expat parser that rejects DTD and entity declarations."""
    parser = expat.ParserCreate(namespace_separator="}")
    parser.StartDoctypeDeclHandler = _forbid_xml_dtd
    parser.EntityDeclHandler = _forbid_xml_dtd
    parser.UnparsedEntityDeclHandler = _forbid_xml_dtd
    parser.NotationDeclHandler = _forbid_xml_dtd
    return parser


def read_bounded_stream(stream: IO[bytes], max_bytes: int | None = None) -> bytes:
    """Read at most max_bytes from a stream without trusting archive metadata."""
    limit = _MAX_REPAIR_BYTES if max_bytes is None else max_bytes
    chunks: list[bytes] = []
    total = 0
    while chunk := stream.read(min(65536, limit - total + 1)):
        total += len(chunk)
        if total > limit:
            raise ValueError("Malformed XML part exceeds the repair limit")
        chunks.append(chunk)
    return b"".join(chunks)


def read_bounded_part(
    archive: ZipFile,
    name: str | ZipInfo,
    *,
    max_bytes: int | None = None,
    pwd: bytes | None = None,
) -> bytes:
    """Decompress a bounded ZIP member using a counting stream rather than ZipInfo.file_size."""
    with archive.open(name, pwd=pwd) as stream:
        return read_bounded_stream(stream, max_bytes=max_bytes)


def _skip_ws(data: bytes, pos: int, stop: int) -> int:
    while pos < stop and data[pos] in _XML_WS:
        pos += 1
    return pos


def _read_one_attribute(data: bytes, pos: int, stop: int) -> tuple[int, int, bytes, bytes] | None:
    """Parse one `name="value"` attribute starting at pos, returning (name_start, end, name, val)."""
    name_start = pos
    while pos < stop and data[pos] in _ATTR_NAME_BYTE:
        pos += 1
    if pos == name_start:
        return None
    name = data[name_start:pos]
    pos = _skip_ws(data, pos, stop)
    if pos >= stop or data[pos] != 0x3D:  # '='
        return None
    pos = _skip_ws(data, pos + 1, stop)
    if pos >= stop or data[pos] not in (0x22, 0x27):  # '"' or "'"
        return None
    val_end = data.find(data[pos], pos + 1, stop)
    if val_end < 0:
        return None
    return name_start, val_end + 1, name, data[pos + 1 : val_end]


def _scan_duplicate_attribute(
    data: bytes, start: int, stop: int, offset: int
) -> tuple[int, int, bytes, bytes, bytes] | None:
    """Scan tag attributes linearly in O(N) without regex backtracking."""
    seen: dict[bytes, bytes] = {}
    pos = start
    while pos < stop:
        ws_start = pos
        pos = _skip_ws(data, pos, stop)
        if pos in (ws_start, stop) or (pos == stop - 1 and data[pos] == 0x2F):
            return None
        if pos > offset:
            return None
        parsed = _read_one_attribute(data, pos, stop)
        if parsed is None:
            return None
        name_start, attr_end, name, value = parsed
        if name_start == offset and name in seen:
            return ws_start, attr_end, name, value, seen[name]
        seen[name] = value
        pos = attr_end
    return None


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
    match = _scan_duplicate_attribute(data, tag.end(), stop, offset)
    if match is None:
        return None
    attr_start, attr_end, name, value, previous = match
    # Sheet visibility does not change the sheet list or cell visibility.
    # Conflicting cell types, styles or coordinates are never guessed.
    if previous == value or (tag[1] == b"sheet" and name == b"state"):
        return data[:attr_start] + data[attr_end:]
    return None


def _repaired_xml(data: bytes) -> bytes:
    """Fix only the exact tag rejected by the XML parser and revalidate the result."""
    for _ in range(16):
        parser = safe_expat_parser()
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
    data = read_bounded_stream(stream)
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
            with repaired_xml_stream(xml) as clean:
                return read(clean)


def _read_relationships(archive: ZipFile, rels_path: str) -> list[tuple[str, str, str, str]]:
    """Parse an OOXML .rels part with DTD rejection and a decompressed byte cap."""
    root = ElementTree.fromstring(read_bounded_part(archive, rels_path), forbid_dtd=True)
    folder = dirname(dirname(rels_path))
    items: list[tuple[str, str, str, str]] = []
    for node in root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rel_id = node.get("Id", "")
        rel_type = node.get("Type", "")
        target = node.get("Target", "")
        mode = node.get("TargetMode", "Internal")
        resolved = (
            normpath(join(folder, target)).lstrip("/") if target and mode != "External" else target
        )
        items.append((rel_id, rel_type, resolved, mode))
    return items


_STRICT_SHEET_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main"
_STRICT_REL_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
_SHEET_NAMESPACES = (SHEET_MAIN_NS, _STRICT_SHEET_NS)
_REL_ID_ATTRS = (f"{{{REL_NS}}}id", f"{{{_STRICT_REL_NS}}}id")


def _sheet_tags(name: str) -> frozenset[str]:
    return frozenset(f"{ns}}}{name}" for ns in _SHEET_NAMESPACES)


def has_pivot_table(archive: ZipFile, sheet_path: str) -> bool:
    """Check for a linked pivot definition without loading the pivot cache."""
    rels = get_rels_path(sheet_path)
    if rels not in archive.NameToInfo:
        return False
    try:
        return any(
            rel_type.endswith("/pivotTable") and mode != "External" and target in archive.NameToInfo
            for _, rel_type, target, mode in _read_relationships(archive, rels)
        )
    except _INVALID_PART:
        # Optional relationship metadata need not prevent reading cell data.
        return False


def sheet_targets(archive: ZipFile) -> dict[str, tuple[str, bool]]:
    """Return sheet_name -> (archive_target_path, is_chartsheet) for Transitional & Strict OOXML."""
    root = read_xml_part(
        archive,
        "xl/workbook.xml",
        lambda stream: ElementTree.fromstring(read_bounded_stream(stream), forbid_dtd=True),
    )
    relations = _read_relationships(archive, "xl/_rels/workbook.xml.rels")
    targets = {
        rel_id: (target, rel_type.endswith("/chartsheet"))
        for rel_id, rel_type, target, mode in relations
        if mode != "External"
    }
    resolved: dict[str, tuple[str, bool]] = {}
    for node in root.findall("./{*}sheets/{*}sheet"):
        rel_id = next((v for attr in _REL_ID_ATTRS if (v := node.get(attr))), None)
        if rel_id and rel_id in targets:
            resolved[node.attrib["name"]] = targets[rel_id]
    return resolved


def worksheet_paths(archive: ZipFile) -> dict[str, str]:
    """Resolve the workbook's own sheet relationships, including absolute and Strict OOXML targets."""
    return {name: target for name, (target, _is_chart) in sheet_targets(archive).items()}


def _parse_row_index(raw: str) -> int:
    """Parse a positive finite worksheet row attribute."""
    val = float(raw)
    if not math.isfinite(val) or val <= 0:
        raise ValueError(f"Invalid row index: {raw!r}")
    return int(val)


def _check_merge_ref(ref: str | None) -> None:
    if not ref:
        return
    left, top, right, bottom = range_boundaries(ref)
    if (
        left is not None
        and top is not None
        and right is not None
        and bottom is not None
        and (right - left + 1) * (bottom - top + 1) > _MAX_GRID_CELLS
    ):
        raise ValueError("Worksheet merged range exceeds grid limit")


def _validate_stream_and_span(stream: IO[bytes], *, check_merges: bool = False) -> None:
    """Validate worksheet XML syntax, forbid DTDs, and bound populated dense-grid span."""
    row_tags = _sheet_tags("row")
    cell_tags = _sheet_tags("c")
    populated_tags = _sheet_tags("v") | _sheet_tags("is")
    merge_tags = _sheet_tags("mergeCell")
    cur_row = cur_col = cell_row = cell_col = 0
    bounds = [0, 0, 0, 0]  # min_row, min_col, max_row, max_col

    def record_populated() -> None:
        if cell_row <= 0 or cell_col <= 0:
            return
        bounds[0] = cell_row if not bounds[0] else min(bounds[0], cell_row)
        bounds[1] = cell_col if not bounds[1] else min(bounds[1], cell_col)
        bounds[2] = max(bounds[2], cell_row)
        bounds[3] = max(bounds[3], cell_col)
        if (bounds[2] - bounds[0] + 1) * (bounds[3] - bounds[1] + 1) > _MAX_GRID_CELLS:
            raise ValueError("Worksheet populated cell span exceeds grid limit")

    def start(tag: str, attrs: dict[str, str]) -> None:
        nonlocal cur_row, cur_col, cell_row, cell_col
        if tag in row_tags:
            cur_row = _parse_row_index(attrs["r"]) if "r" in attrs else cur_row + 1
            cur_col = 0
        elif tag in cell_tags:
            ref = attrs.get("r")
            if ref:
                cell_row, cell_col = coordinate_to_tuple(ref.upper())
                cur_col = cell_col
            else:
                cur_col += 1
                cell_row, cell_col = cur_row, cur_col
        elif tag in populated_tags:
            record_populated()
        elif check_merges and tag in merge_tags:
            _check_merge_ref(attrs.get("ref"))

    parser = safe_expat_parser()
    parser.StartElementHandler = start
    parser.ParseFile(stream)


def validate_worksheet_merges(archive: Any, target: str) -> None:
    """Validate worksheet DTDs and merge-cell spans before DOM read_only=False loading."""
    read_xml_part(
        archive,
        target,
        lambda stream: _validate_stream_and_span(stream, check_merges=True),
    )


def validate_worksheet(source: SourceHandle, sheet: str | None) -> None:
    """Check the selected XML before an unanalysed native read.

    Calamine accepts duplicate cell attributes and may use the last value,
    changing a numeric column into text. Expat validates without building a tree.
    """
    try:
        with source.open_backend() as backend, ZipFile(backend) as archive:
            paths = worksheet_paths(archive)
            if not sheet:
                sheet = next(iter(paths), None)
            if sheet is None or sheet not in paths:
                raise FormatError(f"Sheet '{sheet}' not found", file_path=source.description)
            read_xml_part(archive, paths[sheet], _validate_stream_and_span)
    except _INVALID_PART as exc:
        raise FormatError(
            f"Invalid worksheet XML: {exc}", file_path=source.description, sheet=sheet
        ) from exc


def _count_cache_rows(stream: IO[bytes]) -> tuple[int, int]:
    """Count rows once per cache state, without retaining values or executing formulas."""
    cell_tags = _sheet_tags("c")
    formula_tags = _sheet_tags("f")
    value_tags = _sheet_tags("v")
    row_tags = _sheet_tags("row")
    has_formula = in_value = has_value = False
    cached = missing = False
    rows_cached = rows_missing = 0

    def start(tag: str, attrs: dict[str, str]) -> None:
        nonlocal has_formula, has_value, in_value
        if tag in cell_tags:
            has_formula = has_value = False
        elif tag in formula_tags:
            has_formula = True
        elif tag in value_tags and has_formula:
            in_value = True

    def text(data: str) -> None:
        nonlocal has_value
        has_value |= in_value and bool(data)

    def end(tag: str) -> None:
        nonlocal in_value, cached, missing, rows_cached, rows_missing
        if tag in value_tags:
            in_value = False
        elif tag in cell_tags and has_formula:
            cached |= has_value
            missing |= not has_value
        elif tag in row_tags:
            rows_cached += cached
            rows_missing += missing
            cached = missing = False

    parser = safe_expat_parser()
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
