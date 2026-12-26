"""Open OOXML workbooks while keeping package repairs local to the reader."""

from __future__ import annotations

from posixpath import dirname, join, normpath
from typing import Any
from xml.etree.ElementTree import Element
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError

from defusedxml import ElementTree
from openpyxl.packaging.manifest import Manifest, Override
from openpyxl.reader.excel import ExcelReader
from openpyxl.xml.constants import (
    ARC_ROOT_RELS,
    ARC_SHARED_STRINGS,
    ARC_STYLE,
    ARC_WORKBOOK,
    ARC_WORKBOOK_RELS,
    PKG_REL_NS,
    REL_NS,
    SHARED_STRINGS,
    SHEET_MAIN_NS,
    XLSX,
)

from messy_xlsx._ooxml import (
    _MAX_REPAIR_BYTES,
    SafeZipArchive,
    WorkbookXMLRepair,
    read_bounded_part,
    validate_worksheet_merges,
    worksheet_paths,
)
from messy_xlsx._source import BackendSource

_PART_TYPES = {
    f"{REL_NS}/{name}": name for name in ("officeDocument", "worksheet", "styles", "sharedStrings")
}


def _part(archive: ZipFile, name: str) -> Element:
    data = read_bounded_part(archive, name, max_bytes=_MAX_REPAIR_BYTES)
    root: Element = ElementTree.fromstring(data, forbid_dtd=True)
    return root


def _links(archive: ZipFile, name: str) -> dict[str, tuple[str, str]]:
    """Resolve only internal parts used to identify the workbook and its cell data."""
    root = _part(archive, name)
    if root.tag != f"{{{PKG_REL_NS}}}Relationships":
        raise ValueError("Invalid package relationships")
    folder = dirname(dirname(name))
    ids: set[str] = set()
    links = {}
    for link in root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        key = link.attrib["Id"]
        if not key or key in ids:
            raise ValueError("Ambiguous package relationship")
        ids.add(key)
        kind = _PART_TYPES.get(link.attrib["Type"])
        if kind is None:
            continue
        target = link.attrib["Target"]
        if link.get("TargetMode", "Internal") != "Internal" or not target:
            raise ValueError("Expected an internal package part")
        path = normpath(join(folder, target)).removeprefix("/")
        if not path.startswith("xl/") or path not in archive.NameToInfo:
            raise ValueError("Missing spreadsheet part")
        links[key] = (kind, path)
    return links


def _verify_sheets(archive: ZipFile, links: dict[str, tuple[str, str]]) -> None:
    book = _part(archive, ARC_WORKBOOK)
    if book.tag != f"{{{SHEET_MAIN_NS}}}workbook":
        raise ValueError("Invalid workbook metadata")
    sheets = book.findall(f"./{{{SHEET_MAIN_NS}}}sheets/{{{SHEET_MAIN_NS}}}sheet")
    names = {sheet.attrib["name"].casefold() for sheet in sheets}
    numbers = {int(sheet.attrib["sheetId"]) for sheet in sheets}
    if "" in names or len(names) != len(sheets) or len(numbers) != len(sheets):
        raise ValueError("Ambiguous sheet names or identifiers")
    ids = {sheet.attrib[f"{{{REL_NS}}}id"] for sheet in sheets}
    targets = {key: path for key, (kind, path) in links.items() if kind == "worksheet"}
    if not sheets or len(ids) != len(sheets) or ids != targets.keys():
        raise ValueError("Cannot resolve every worksheet")
    paths = [path for _, path in links.values()]
    if len(set(paths)) != len(paths) or ARC_WORKBOOK in paths:
        raise ValueError("Ambiguous workbook part targets")


def _recovered_manifest(archive: ZipFile) -> Manifest:
    """Reconstruct the two lookups openpyxl needs, without synthesizing any cells."""
    if len(archive.infolist()) != len(archive.NameToInfo):
        raise ValueError("Duplicate package entries")
    root = _links(archive, ARC_ROOT_RELS)
    if list(root.values()) != [("officeDocument", ARC_WORKBOOK)]:
        raise ValueError("Cannot determine the workbook part")
    links = _links(archive, ARC_WORKBOOK_RELS)
    _verify_sheets(archive, links)

    # openpyxl always loads styles at their standard location. Never proceed
    # with an unresolved number format or a guessed shared-string dictionary.
    styles = [path for kind, path in links.values() if kind == "styles"]
    if styles != ([ARC_STYLE] if ARC_STYLE in archive.NameToInfo else []):
        raise ValueError("Ambiguous style table")
    strings = [path for kind, path in links.values() if kind == "sharedStrings"]
    if len(strings) > 1 or (
        ARC_SHARED_STRINGS in archive.NameToInfo and ARC_SHARED_STRINGS not in strings
    ):
        raise ValueError("Ambiguous shared strings")
    overrides = [Override("/" + ARC_WORKBOOK, XLSX)]
    if strings:
        overrides.append(Override("/" + strings[0], SHARED_STRINGS))
    return Manifest(Override=overrides)


class WorkbookReader(ExcelReader):
    """Use the normal openpyxl reader unless a specific metadata part failed."""

    # ExcelReader uses a ZipFile or its read-through metadata repair view.
    archive: Any

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self.archive = SafeZipArchive(self.archive)

    def read_manifest(self) -> None:
        try:
            super().read_manifest()
        except (BadZipFile, EOFError, KeyError, SyntaxError, ZlibError):
            self.package = _recovered_manifest(self.archive)

    def read_workbook(self) -> None:
        try:
            super().read_workbook()
        except SyntaxError:
            self.archive = WorkbookXMLRepair(self.archive)
            super().read_workbook()

    def read_worksheets(self) -> None:
        if not self.read_only:
            raw_archive = getattr(self.archive, "_archive", self.archive)
            try:
                targets = worksheet_paths(raw_archive)
            except Exception:
                targets = {}
            for target in targets.values():
                if target in raw_archive.NameToInfo:
                    validate_worksheet_merges(raw_archive, target)
        super().read_worksheets()

    def read_chartsheet(self, sheet: Any, rel: Any) -> None:
        """Guard against openpyxl's read_only chartsheet bug when rels is an empty list."""
        try:
            super().read_chartsheet(sheet, rel)
        except AttributeError:
            return


def load_workbook(
    source: BackendSource, *, read_only: bool, data_only: bool = False, keep_links: bool = True
) -> Any:
    """Close on failure. Successful lazy workbooks own their archive until close()."""
    reader = WorkbookReader(source, read_only=read_only, data_only=data_only, keep_links=keep_links)
    try:
        reader.read()
        return reader.wb
    except BaseException:
        reader.archive.close()
        raise
