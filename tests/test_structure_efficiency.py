"""Structure analysis must keep physical coordinates without retaining full worksheets."""

from io import BytesIO
from zipfile import ZipFile

import openpyxl
import pytest
from python_calamine import CalamineError

from messy_xlsx.detection import StructureAnalyzer
from messy_xlsx.exceptions import StructureError

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("underreported", [True, False])
def test_sparse_sheet_does_not_materialize_its_declared_rectangle(
    tmp_path, monkeypatch, underreported
):
    path = tmp_path / "sparse.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Name"
    ws["B1"] = "Value"
    ws["B2"] = 2
    ws["XFD1048576"] = 42
    ws.row_dimensions[1048576].hidden = True
    wb.save(path)
    wb.close()

    if underreported:
        contents = BytesIO(path.read_bytes())
        with ZipFile(contents) as src, ZipFile(path, "w") as out:
            for item in src.infolist():
                xml = src.read(item)
                if item.filename == "xl/worksheets/sheet1.xml":
                    assert b"A1:XFD1048576" in xml
                    xml = xml.replace(b"A1:XFD1048576", b"A1:B2")
                out.writestr(item, xml)

    analyzer = StructureAnalyzer()

    def dense_read(*_args):
        pytest.fail("A sparse sheet needs a streaming read")

    monkeypatch.setattr(analyzer, "_native_sample", dense_read)
    result = analyzer.analyze(path, "Sheet")
    assert (result.data_end_col, result.data_end_row) == (16384, 1048576)
    assert result.hidden_rows == [1048576]
    assert 3 in result.blank_rows
    assert len(result.blank_rows) <= 10_000
    assert 16384 in result.sparse_columns


@pytest.mark.parametrize("hidden", [True, False])
def test_dimensionless_worksheet_keeps_late_rows_and_separators(tmp_path, monkeypatch, hidden):
    path = tmp_path / "report.xlsx"
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Report")
    ws.append(["Item", "Amount", "Calculated"])
    ws.append(["A", 100, "=B2*2"])
    if hidden:
        ws.row_dimensions[2100].hidden = True
    for number in range(3, 2201):
        ws.append([] if number in {1311, 1312} else ["Item", number, 0])
    ws.append(["Prepared by the sales team"])
    wb.save(path)
    wb.close()

    def materialize(*_args, **_kwargs):
        pytest.fail("The ordinary path should not materialize an openpyxl workbook")

    monkeypatch.setattr("messy_xlsx.detection.structure_analyzer.load_workbook", materialize)
    result = StructureAnalyzer().analyze(path, "Report")
    assert result.data_end_row == 2201
    assert result.data_end_col == 3
    assert result.hidden_rows == ([2100] if hidden else [])
    assert result.has_formulas
    assert result.suggested_skip_footer == 1
    assert result.blank_rows == [1311, 1312]
    assert result.num_tables == 2
    assert result.table_ranges[0]["end_row"] == 1310
    late_table = result.table_ranges[1]
    assert late_table["start_row"] == 1313
    assert late_table["end_row"] == 2201
    # Its start is outside the preview. Do not reuse the first table's header.
    assert late_table["header_row"] is None


def test_native_and_streamed_evidence_match_with_offsets_and_formats(tmp_path, monkeypatch):
    path = tmp_path / "offsets.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["C4"] = "Sales report"
    ws.merge_cells("C4:E4")
    ws["C5"] = "Name"
    ws["D5"] = "Amount"
    ws["E5"] = "Tax"
    ws["C6"] = "North"
    ws["D6"] = 1234.56
    ws["D6"].number_format = "#.##0,00"
    ws["E6"] = "=D6*0.1"
    ws["E12"] = "=1+1"
    ws.column_dimensions.group("D", "E", hidden=True)
    wb.save(path)
    wb.close()

    analyzer = StructureAnalyzer()

    def no_fallback(*_args):
        pytest.fail("The reference read must exercise the native backend")

    with monkeypatch.context() as patch:
        patch.setattr(analyzer, "_openpyxl_sample", no_fallback)
        native = analyzer.analyze(path, "Sheet")
    assert (native.data_start_row, native.data_start_col) == (4, 3)
    assert (native.data_end_row, native.data_end_col) == (6, 5)
    assert native.header_row == 5
    assert native.merged_ranges == [(4, 3, 4, 5)]
    assert native.hidden_columns == [4, 5]
    assert native.detected_locale == "de_DE"
    assert native.has_formulas

    def unsupported(*_args):
        raise CalamineError("unsupported workbook")

    monkeypatch.setattr(analyzer, "_native_sample", unsupported)
    assert analyzer.analyze(path, "Sheet", force=True) == native


def test_format_only_sheet_preserves_layout_without_inventing_data(tmp_path):
    path = tmp_path / "blank.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.merge_cells("B3:D3")
    ws.row_dimensions[3].hidden = True
    wb.save(path)
    wb.close()

    result = StructureAnalyzer().analyze(path, "Sheet")
    assert result.is_empty
    assert result.merged_ranges == [(3, 2, 3, 4)]
    assert result.hidden_rows == [3]


def test_unreadable_package_errors_keep_context_and_restore_cursor():
    stream = BytesIO()
    with ZipFile(stream, "w") as package:
        package.writestr("unrelated.txt", "not a workbook")
    stream.seek(4)
    with pytest.raises(StructureError) as caught:
        StructureAnalyzer().analyze(stream, "Data")
    assert caught.value.context["sheet"] == "Data"
    assert stream.tell() == 4


@pytest.mark.parametrize("merged", [True, False])
@pytest.mark.parametrize(
    ("padding", "gap", "patterns"),
    [(0, 0, None), (2, 1, None), (1, 0, ["unrelated"]), (3, 1, ["Region", "Amount"])],
)
def test_two_column_headers_win_over_a_single_title(merged, padding, gap, patterns):
    stream = BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    title = padding + 1
    ws.cell(title, 1, "Sales")
    if merged:
        ws.merge_cells(start_row=title, end_row=title, start_column=1, end_column=2)
    if gap:
        ws.append([])
    ws.append(["Region", "Amount"])
    ws.append(["North", 123])
    wb.save(stream)
    wb.close()

    result = StructureAnalyzer().analyze(stream, "Sheet", header_patterns=patterns)
    assert result.header_row == title + gap + 1
    assert result.metadata_rows == [title]
    assert result.suggested_skip_rows == result.header_row - 1
    assert 0 < result.header_confidence <= 1


def test_missing_dimensions_can_hide_distant_values_after_hidden_rows(tmp_path, monkeypatch):
    path = tmp_path / "dimensionless.xlsx"
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Sales")
    ws.row_dimensions[3].hidden = True
    ws.append(["Name", "Qty"])
    for n in range(2500):
        ws.append(["Item", n])
    wb.save(path)
    wb.close()
    modified = BytesIO()
    with ZipFile(path) as src, ZipFile(modified, "w") as out:
        for item in src.infolist():
            xml = src.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                assert b"<dimension " not in xml
                xml = xml.replace(
                    b"</sheetData>",
                    b'<row r="1048576"><c r="XFD1048576"><v>99</v></c></row></sheetData>',
                )
            out.writestr(item, xml)
    path.write_bytes(modified.getvalue())

    def dense_read(*args):
        pytest.fail("A distant value in a dimensionless sheet needs a streaming read")

    monkeypatch.setattr(StructureAnalyzer, "_native_sample", dense_read)
    result = StructureAnalyzer().analyze(path, "Sales")
    assert (result.data_end_row, result.data_end_col) == (1048576, 16384)
    assert result.hidden_rows == [3]
