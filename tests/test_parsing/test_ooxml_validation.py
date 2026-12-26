"""Worksheet integrity must not depend on the header sample or the chosen reader."""

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
import pytest
from openpyxl.utils import get_column_letter

from messy_xlsx import (
    FileError,
    FormatError,
    MessyWorkbook,
    MultiSheetParser,
    StructureError,
    analyze_excel,
    formula_cache_counts,
    read_excel,
)
from messy_xlsx.parsing import ParseOptions, XLSXHandler

pytestmark = pytest.mark.contract


def _edit_first_sheet(source, edit):
    target = BytesIO()
    with ZipFile(source) as archive, ZipFile(target, "w", compression=ZIP_DEFLATED) as rewritten:
        for part in archive.namelist():
            content = archive.read(part)
            if part == "xl/worksheets/sheet1.xml":
                content = edit(content)
            rewritten.writestr(part, content)
    target.seek(9)
    return target


def _duplicate_attribute(
    *, height, width, row, value, duplicate=b't="b"', hidden=False, sparse=False
):
    """Inject a duplicate attribute into one numeric cell of a known table."""
    source = BytesIO()
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Measurements"
    sheet.append([f"Measure {i}" for i in range(width)])
    for index in range(2, height + 1):
        sheet.append([index * width + col for col in range(width)])
    sheet.cell(row, width, value)
    if hidden:
        sheet.row_dimensions[height - 1].hidden = True
    if sparse:
        sheet["XFD1048576"] = 23
    book.create_sheet("Summary").append(["Cached", "=A1"])
    book.save(source)
    book.close()

    coordinate = f"{get_column_letter(width)}{row}".encode()
    cell = b'<c r="' + coordinate + b'" t="n"'

    def duplicate_cell(content):
        assert content.count(cell) == 1
        return content.replace(cell, cell + b" " + duplicate)

    return _edit_first_sheet(source, duplicate_cell)


@pytest.fixture(scope="module")
def measurements():
    """Generate several blocks of records with no declared dimensions."""
    source = BytesIO()
    book = openpyxl.Workbook(write_only=True)
    sheet = book.create_sheet("Measurements")
    sheet.append(["Position", "Flag"])
    for row in range(2, 1302):
        sheet.append([row, row % 2])
    book.save(source)
    book.close()
    return source.getvalue()


@pytest.mark.parametrize(("split", "trailing_space"), [(2, 0), (5, 0), (17, 65536)])
def test_split_visibility_attribute_and_delayed_end_of_tag(measurements, split, trailing_space):
    def edit(xml):
        prefix = b'<row r="719"'
        start = xml.index(prefix) + len(prefix)
        # Split the attribute name, or put its closing bracket several blocks
        # after the last mention of visibility.
        padding = 1 + (-start - split - 1) % 32768
        marker = b" " * padding + b'hidden="1"' + b" " * trailing_space
        return xml[:start] + marker + xml[start:]

    source = _edit_first_sheet(BytesIO(measurements), edit)
    with MessyWorkbook(source) as workbook:
        assert workbook.get_structure().hidden_rows == [719]
        visible = workbook.to_dataframe()
    assert visible["position"].tolist() == [i for i in range(2, 1302) if i != 719]
    assert source.tell() == 9 and not source.closed


@pytest.mark.parametrize("hidden_row", [None, 3, 1301])
@pytest.mark.parametrize("defect", ["truncated", "conflict"])
def test_late_damage_is_detected_after_visibility_scan(measurements, hidden_row, defect):
    def edit(xml):
        if hidden_row:
            prefix = f'<row r="{hidden_row}"'.encode()
            assert xml.count(prefix) == 1
            xml = xml.replace(prefix, prefix + b' hidden="1"')
        if defect == "truncated":
            # A full last block can delay the parse error until EOF.
            xml = xml[: xml.index(b"</worksheet>")]
            return xml + b" " * (-len(xml) % 32768)
        cell = b'r="B1299" t="n"'
        assert xml.count(cell) == 1
        return xml.replace(cell, cell + b' t="b"')

    source = _edit_first_sheet(BytesIO(measurements), edit)
    with pytest.raises(StructureError):
        read_excel(source)
    with pytest.raises(FormatError):
        formula_cache_counts(source)
    assert source.tell() == 9 and not source.closed


def test_dimensionless_ui_repair_preserves_late_visibility(measurements):
    def edit(xml):
        assert b"<dimension " not in xml
        assert xml.count(b"<sheetView ") == 1
        xml = xml.replace(b"<sheetView ", b'<sheetView showGridLines="0" showGridLines="1" ')
        return xml.replace(b'<row r="1090"', b'<row r="1090" hidden="1"')

    source = _edit_first_sheet(BytesIO(measurements), edit)
    result = read_excel(source)
    assert result["position"].tolist() == [i for i in range(2, 1302) if i != 1090]
    assert source.tell() == 9 and not source.closed


@pytest.mark.parametrize(
    ("height", "width", "row", "value", "hidden", "sparse"),
    [
        (16, 2, 2, 1, False, False),
        (900, 2, 500, 1, False, False),
        (1550, 4, 1549, 0, False, False),
        (101, 53, 101, 1, False, False),
        (830, 3, 612, 12, False, False),
        (405, 8, 404, 1, True, False),
        (71, 2, 70, 4, False, True),
    ],
)
def test_conflicting_cell_types_rejected_everywhere(height, width, row, value, hidden, sparse):
    source = _duplicate_attribute(
        height=height, width=width, row=row, value=value, hidden=hidden, sparse=sparse
    )
    original = source.getvalue()
    with pytest.raises(StructureError) as caught:
        read_excel(source, sheet="Measurements")
    assert caught.value.context["sheet"] == "Measurements"
    assert not source.closed and source.tell() == 9
    with pytest.raises(FormatError):
        formula_cache_counts(source, ["Measurements"])
    assert formula_cache_counts(source, ["Summary"]) == {"Summary": (0, 1)}
    assert not source.closed and source.tell() == 9
    assert source.getvalue() == original


@pytest.mark.parametrize("attribute", [b't="b"', b's="0" s="2"', b"r='A55'"])
def test_raw_and_manual_readers_reject_conflicting_data(tmp_path, attribute):
    source = _duplicate_attribute(height=901, width=3, row=825, value=1, duplicate=attribute)
    path = tmp_path / "conflict.xlsx"
    path.write_bytes(source.getvalue())
    with pytest.raises(FormatError):
        XLSXHandler().parse(source, None, ParseOptions())
    with pytest.raises(FormatError):
        XLSXHandler().parse(source, "Measurements", ParseOptions(cell_range="A701:C850"))
    assert not source.closed and source.tell() == 9
    with pytest.raises(FormatError):
        MultiSheetParser(path).read_raw_sheet("Measurements")
    with pytest.raises(FormatError):
        read_excel(path, auto_detect=False, include_hidden=True)
    info, _ = analyze_excel(path)
    assert info.skip_reason and info.skip_reason.startswith("Parse error")
    assert path.read_bytes() == source.getvalue()


@pytest.mark.parametrize("row", [2, 403, 1100])
def test_identical_duplicates_preserve_all_records_and_formula_counts(row):
    source = _duplicate_attribute(height=1100, width=2, row=row, value=17, duplicate=b"t='n'")
    original = source.getvalue()
    expected = [(i * 2, 17 if i == row else i * 2 + 1) for i in range(2, 1101)]
    for frame in (
        read_excel(source, sheet="Measurements"),
        XLSXHandler().parse(source, "Measurements", ParseOptions()),
        XLSXHandler().parse(source, "Measurements", ParseOptions(ignore_hidden=True)),
    ):
        assert list(frame.itertuples(index=False, name=None)) == expected
    assert formula_cache_counts(source) == {"Measurements": (0, 0), "Summary": (0, 1)}
    assert not source.closed and source.tell() == 9
    assert source.getvalue() == original


def test_sparse_repair_retains_physical_coordinates_and_hidden_rows():
    source = _duplicate_attribute(
        height=1100, width=3, row=724, value=19, duplicate=b't="n"', hidden=True, sparse=True
    )
    with MessyWorkbook(source) as workbook:
        structure = workbook.get_structure("Measurements")
        assert (structure.data_end_row, structure.data_end_col) == (1048576, 16384)
        assert structure.hidden_rows == [1099]
    options = ParseOptions(cell_range="C722:C726", header_rows=0, ignore_hidden=True)
    frame = XLSXHandler().parse(source, "Measurements", options)
    assert frame["col_0"].tolist() == [2168, 2171, 19, 2177, 2180]
    assert source.tell() == 9 and not source.closed


def test_missing_formula_cache_input_has_file_context(tmp_path):
    path = tmp_path / "missing.xlsx"
    with pytest.raises(FileError) as caught:
        formula_cache_counts(path)
    assert caught.value.context["file_path"] == str(path)


@pytest.mark.parametrize("content", [b"not a workbook", b"PK\x03\x04truncated", None])
def test_bad_formula_cache_archive_returns_typed_error_and_restores_cursor(content):
    source = BytesIO(content)
    if content is None:
        with ZipFile(source, "w") as archive:
            archive.writestr("missing-parts", b"")
    source.seek(3)
    with pytest.raises(FormatError) as caught:
        formula_cache_counts(source)
    assert caught.value.context["file_path"] == "<stream>"
    assert source.tell() == 3 and not source.closed


def test_cached_analysis_does_not_validate_a_replacement_file(tmp_path):
    path = tmp_path / "preview.xlsx"
    initial = _duplicate_attribute(height=615, width=3, row=410, value=1, duplicate=b't="n"')
    path.write_bytes(initial.getvalue())
    info, _ = analyze_excel(path)
    assert info.row_count == 615 and info.skip_reason is None
    raw = MultiSheetParser(path).read_raw_sheet(info.name)
    assert raw.shape == (614, 3) and raw.iloc[408, 2] == 1

    replacement = _duplicate_attribute(height=620, width=3, row=410, value=1)
    path.write_bytes(replacement.getvalue())
    with pytest.raises(FormatError):
        MultiSheetParser(path).read_raw_sheet(info.name)
    assert formula_cache_counts(path, ["Summary"]) == {"Summary": (0, 1)}


def test_ooxml_repair_enforces_byte_and_attribute_limits(monkeypatch):
    from messy_xlsx import _ooxml

    xml_with_17_dups = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
        + b"".join(
            f'<row r="{i}"><c r="A{i}" t="n" t="n"><v>{i}</v></c></row>'.encode()
            for i in range(1, 18)
        )
        + b"</sheetData></worksheet>"
    )
    with pytest.raises(ValueError, match="Too many malformed XML attributes"):
        _ooxml._repaired_xml(xml_with_17_dups)

    monkeypatch.setattr(_ooxml, "_MAX_REPAIR_BYTES", 32)
    with pytest.raises(ValueError, match="exceeds the repair limit"):
        _ooxml.repaired_xml_stream(BytesIO(b"<root>" + b"x" * 64 + b"</root>"))


def test_workbook_xml_repair_passthrough_and_malformed_pivot_rels():
    from messy_xlsx import _ooxml

    buf = BytesIO()
    with ZipFile(buf, "w") as archive:
        archive.writestr("xl/other.xml", b"<ok/>")
        archive.writestr("xl/worksheets/_rels/sheet1.xml.rels", b"<Relationships><broken>")
    buf.seek(0)
    with ZipFile(buf) as archive:
        repair = _ooxml.WorkbookXMLRepair(archive)
        assert repair.read("xl/other.xml") == b"<ok/>"
        assert _ooxml.has_pivot_table(archive, "xl/worksheets/sheet1.xml") is False
        assert _ooxml.has_pivot_table(archive, "xl/worksheets/sheet2.xml") is False
