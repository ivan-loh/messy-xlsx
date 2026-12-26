"""Content-type recovery must depend on intact package relationships and preserve data."""

from datetime import datetime
from io import BytesIO
from struct import unpack_from
from zipfile import ZIP_DEFLATED, ZipFile
from zlib import error as ZlibError

import openpyxl
import pandas as pd
import pytest
from openpyxl.xml.constants import ARC_CONTENT_TYPES, ARC_WORKBOOK_RELS, REL_NS

from messy_xlsx import FormatError, MessyWorkbook, StructureError, read_excel, read_excel_tables

pytestmark = pytest.mark.contract


def _book(*, shared=False):
    book = openpyxl.Workbook()
    for number, sheet in enumerate((book.active, book.create_sheet())):
        sheet.append(["Label", "When", "Number"])
        for i in range(1, 6):
            sheet.append(["sample", datetime(2025, 2, i), 100 * number + i])
    book.active.row_dimensions[3].hidden = True
    data = BytesIO()
    book.save(data)
    book.close()
    parts = _parts(data)
    if shared:
        strings = b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>sample</t></si></sst>'
        parts["xl/sharedStrings.xml"] = strings
        parts[ARC_CONTENT_TYPES] = parts[ARC_CONTENT_TYPES].replace(
            b"</Types>",
            b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
        )
        link = (
            f'<Relationship Id="strings" Type="{REL_NS}/sharedStrings" Target="sharedStrings.xml"/>'
        )
        parts[ARC_WORKBOOK_RELS] = parts[ARC_WORKBOOK_RELS].replace(
            b"</Relationships>", link.encode() + b"</Relationships>"
        )
        for name in parts:
            if name.startswith("xl/worksheets/"):
                parts[name] = parts[name].replace(
                    b't="inlineStr"><is><t>sample</t></is>', b't="s"><v>0</v>'
                )
    return parts


def _parts(source):
    with ZipFile(source) as archive:
        return {entry: archive.read(entry) for entry in archive.namelist()}


def _package(parts):
    data = BytesIO()
    with ZipFile(data, "w", compression=ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    data.seek(5)
    return data


def _damage(parts, defect):
    if defect == "missing":
        del parts[ARC_CONTENT_TYPES]
    elif defect == "xml":
        parts[ARC_CONTENT_TYPES] = b"<Types><broken>"
    data = _package(parts)
    if defect == "compression":
        with ZipFile(data) as archive:
            header = archive.getinfo(ARC_CONTENT_TYPES).header_offset
        buf = bytearray(data.getvalue())
        name_size, extra_size = unpack_from("<HH", buf, header + 26)
        buf[header + 30 + name_size + extra_size] |= 6
        data = BytesIO(buf)
        with ZipFile(data) as archive, pytest.raises(ZlibError):
            archive.read(ARC_CONTENT_TYPES)
        data.seek(5)
    return data


@pytest.mark.parametrize("defect", ["compression", "xml", "missing"])
@pytest.mark.parametrize("shared", [True, False])
def test_recover_only_content_types(defect, shared, tmp_path):
    parts = _book(shared=shared)
    good = _package(parts)
    damaged = _damage(parts, defect)
    original = damaged.getvalue()
    path = tmp_path / "generated.xlsx"
    path.write_bytes(original)
    for source in (damaged, path):
        with MessyWorkbook(source) as workbook:
            assert workbook.sheet_names == ["Sheet", "Sheet1"]
            assert workbook.get_cell("Sheet1", 2, 1).value == "sample"
            assert workbook.get_cell("Sheet", 2, 2).value == datetime(2025, 2, 1)
        for name in ("Sheet", "Sheet1"):
            options = {"auto_detect": False, "cell_range": "A1:C6"}
            expected = read_excel(good, sheet=name, **options)
            actual = read_excel(source, sheet=name, **options)
            pd.testing.assert_frame_equal(actual, expected, check_exact=True)
            (expected_table,) = read_excel_tables(good, sheet=name)
            (table,) = read_excel_tables(source, sheet=name)
            pd.testing.assert_frame_equal(table, expected_table, check_exact=True)
    assert damaged.tell() == 5 and not damaged.closed
    assert damaged.getvalue() == path.read_bytes() == original


@pytest.mark.parametrize(
    "problem", ["missing_sheet", "external", "duplicate_id", "missing_strings"]
)
def test_damaged_manifest_never_guesses_ambiguous_parts(problem):
    parts = _book(shared=True)
    if problem == "missing_sheet":
        del parts["xl/worksheets/sheet2.xml"]
    elif problem == "missing_strings":
        del parts["xl/sharedStrings.xml"]
    else:
        relations = parts[ARC_WORKBOOK_RELS]
        if problem == "external":
            changed = relations.replace(b'Id="rId2"', b'Id="rId2" TargetMode="External"')
        else:
            changed = relations.replace(b'Id="rId2"', b'Id="rId1"')
        assert changed != relations
        parts[ARC_WORKBOOK_RELS] = changed
    source = _damage(parts, "xml")
    with pytest.raises((FormatError, StructureError)):
        read_excel(source, sheet="Sheet", auto_detect=False, cell_range="A1:C6")
    assert source.tell() == 5 and not source.closed


@pytest.mark.parametrize(
    ("member", "before", "after"),
    [
        ("xl/workbook.xml", b'name="Sheet1"', b'name="sheet"'),
        ("xl/workbook.xml", b'sheetId="2"', b'sheetId="01"'),
        (ARC_WORKBOOK_RELS, b"/xl/worksheets/sheet2.xml", b"/xl/worksheets/sheet1.xml"),
        (ARC_WORKBOOK_RELS, b"/xl/worksheets/sheet2.xml", b"/xl/styles.xml"),
        (ARC_WORKBOOK_RELS, (REL_NS + "/worksheet").encode(), b"worksheet"),
    ],
)
def test_manifest_rejects_conflicting_sheet_metadata(member, before, after):
    parts = _book()
    assert before in parts[member]
    parts[member] = parts[member].replace(before, after, 1)
    source = _damage(parts, "xml")
    with pytest.raises((FormatError, StructureError)):
        read_excel(source, sheet="Sheet", auto_detect=False, cell_range="A1:C6")
    assert source.tell() == 5 and not source.closed


def test_failure_closes_the_archive_and_preserves_the_borrowed_input(monkeypatch):
    from messy_xlsx import _excel_reader

    parts = _book()
    del parts[ARC_WORKBOOK_RELS]
    data = _damage(parts, "compression")
    archives = []
    original = _excel_reader.WorkbookReader.read_manifest

    def record(reader):
        archives.append(reader.archive)
        return original(reader)

    monkeypatch.setattr(_excel_reader.WorkbookReader, "read_manifest", record)
    with pytest.raises(KeyError):
        _excel_reader.load_workbook(data, read_only=True)
    assert len(archives) == 1 and archives[0].fp is None
    assert not data.closed


def test_bad_manifest_with_ambiguous_workbook_still_fails():
    parts = _book()
    link = (
        b'<Relationship Id="other" '
        b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        b'Target="xl/workbook.xml"/>'
    )
    parts["_rels/.rels"] = parts["_rels/.rels"].replace(
        b"</Relationships>", link + b"</Relationships>"
    )
    data = _damage(parts, "xml")
    with pytest.raises(FormatError):
        read_excel_tables(data)
    assert data.tell() == 5 and not data.closed


def test_manifest_recovery_rejects_oversized_metadata_part(monkeypatch):
    from messy_xlsx import _excel_reader

    parts = _book()
    source = _damage(parts, "xml")
    monkeypatch.setattr(_excel_reader, "_MAX_REPAIR_BYTES", 32)
    with pytest.raises((FormatError, StructureError)):
        read_excel(source, sheet="Sheet", auto_detect=False, cell_range="A1:C6")
    assert source.tell() == 5 and not source.closed


@pytest.mark.filterwarnings("ignore:Duplicate name:UserWarning")
def test_manifest_recovery_rejects_duplicate_zip_entries():
    parts = _book()
    del parts[ARC_CONTENT_TYPES]
    data = BytesIO()
    with ZipFile(data, "w", compression=ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
        archive.writestr("xl/workbook.xml", parts["xl/workbook.xml"])
    data.seek(5)
    with pytest.raises((FormatError, StructureError)):
        read_excel(data, sheet="Sheet", auto_detect=False, cell_range="A1:C6")
    assert data.tell() == 5 and not data.closed


@pytest.mark.parametrize(
    "case",
    [
        "path_traversal",
        "invalid_rels_root",
        "invalid_workbook_root",
        "unreferenced_styles",
        "unreferenced_shared_strings",
    ],
)
def test_manifest_recovery_rejects_unsafe_or_unreferenced_parts(case):
    parts = _book(shared=(case == "unreferenced_shared_strings"))
    if case == "path_traversal":
        parts[ARC_WORKBOOK_RELS] = parts[ARC_WORKBOOK_RELS].replace(
            b"/xl/worksheets/sheet2.xml", b"../outside.xml"
        )
    elif case == "invalid_rels_root":
        parts["_rels/.rels"] = b"<NotRelationships/>"
    elif case == "invalid_workbook_root":
        parts["xl/workbook.xml"] = b"<notWorkbook/>"
    elif case == "unreferenced_styles":
        # Remove the styles relationship while leaving xl/styles.xml in archive
        import re

        parts[ARC_WORKBOOK_RELS] = re.sub(
            rb"<Relationship[^>]*styles[^>]*/>", b"", parts[ARC_WORKBOOK_RELS]
        )
    elif case == "unreferenced_shared_strings":
        import re

        parts[ARC_WORKBOOK_RELS] = re.sub(
            rb"<Relationship[^>]*sharedStrings[^>]*/>", b"", parts[ARC_WORKBOOK_RELS]
        )
    source = _damage(parts, "xml")
    with pytest.raises((FormatError, StructureError)):
        read_excel(source, sheet="Sheet", auto_detect=False, cell_range="A1:C6")
    assert source.tell() == 5 and not source.closed
