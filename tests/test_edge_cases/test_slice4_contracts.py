"""Contract tests for Slice 4 format, CSV, window, structure, chartsheet, and lifecycle fixes."""

from __future__ import annotations

import pickle
import struct
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import (
    FormatError,
    MessyWorkbook,
    MultiSheetOptions,
    MultiSheetParser,
    UnsupportedFunctionError,
    analyze_structure,
    formula_cache_counts,
    read_all_sheets,
    read_excel,
)
from messy_xlsx._source import SourceHandle
from messy_xlsx._worksheet import _active_book, share_workbook
from messy_xlsx.detection import FormatDetector, StructureAnalyzer
from messy_xlsx.parsing import CSVHandler, ParseOptions, XLSXHandler

pytestmark = pytest.mark.contract


def _build_minimal_encrypted_ooxml_cfb() -> bytes:
    """Build a minimal valid CFB v3 (512-byte sector) OLE2 container with EncryptionInfo stream."""
    sector_size = 512
    # Header (512 bytes): magic, minor=0x003E, major=3, byte_order=0xFFFE, sector_shift=9,
    # mini_shift=6, total_fat_sectors=1, first_dir_sector=1, mini_cutoff=4096,
    # first_minifat=0xFFFFFFFE, first_difat=0xFFFFFFFE, DIFAT[0]=0 (FAT at sector 0)
    header = bytearray(sector_size)
    header[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<HHHH", header, 24, 0x003E, 0x0003, 0xFFFE, 9)
    struct.pack_into("<H", header, 32, 6)
    struct.pack_into("<I", header, 44, 1)  # 1 FAT sector
    struct.pack_into("<I", header, 48, 1)  # Directory starts at sector 1
    struct.pack_into("<I", header, 56, 4096)
    struct.pack_into("<IIII", header, 60, 0xFFFFFFFE, 0, 0xFFFFFFFE, 0)
    difat = [0] + [0xFFFFFFFF] * 108
    struct.pack_into("<109I", header, 76, *difat)

    # Sector 0: FAT (sector 0 = FATSECT 0xFFFFFFFD, sector 1 = ENDOFCHAIN 0xFFFFFFFE, rest FREE)
    fat = bytearray(sector_size)
    fat_entries = [0xFFFFFFFD, 0xFFFFFFFE] + [0xFFFFFFFF] * 126
    struct.pack_into("<128I", fat, 0, *fat_entries)

    # Sector 1: Directory entries (128 bytes each): Root Entry, EncryptionInfo, EncryptedPackage
    directory = bytearray(sector_size)

    def _write_dir_entry(slot: int, name: str, obj_type: int) -> None:
        base = slot * 128
        encoded = (name + "\x00").encode("utf-16-le")
        directory[base : base + len(encoded)] = encoded
        struct.pack_into("<H", directory, base + 64, len(encoded))
        directory[base + 66] = obj_type
        directory[base + 67] = 1  # black
        struct.pack_into("<III", directory, base + 68, 0xFFFFFFFF, 0xFFFFFFFF, 0xFFFFFFFF)

    _write_dir_entry(0, "Root Entry", 5)
    _write_dir_entry(1, "EncryptionInfo", 2)
    _write_dir_entry(2, "EncryptedPackage", 2)
    return bytes(header + fat + directory)


def test_ole2_encrypted_ooxml_detected_and_rejected_cleanly():
    """OLE2 CFB containing EncryptionInfo is classified as encrypted XLSX and raises FormatError."""
    raw = _build_minimal_encrypted_ooxml_cfb()
    stream = BytesIO(raw)
    stream.seek(4)

    detector = FormatDetector()
    info = detector.detect(stream)
    assert info.format_type == "xlsx"
    assert info.is_encrypted is True
    assert detector.validate(stream) == (False, "File is encrypted")

    with pytest.raises(FormatError, match="encrypted"):
        MessyWorkbook(stream)
    assert not stream.closed and stream.tell() == 4


@pytest.mark.parametrize(
    "payload",
    [
        b"<html><body><table><tr><td>a,b</td><td>1,2</td></tr></table></body></html>",
        b'<?xml version="1.0"?><Workbook><Worksheet/></Workbook>',
        "<html><body><table><tr><td>a,b</td></tr></table></body></html>".encode("utf-16"),
    ],
    ids=["html", "xml2003", "utf16-html"],
)
def test_stream_html_or_xml_disguised_as_xls_raises_format_error(payload):
    """BytesIO HTML/XML2003 with an Excel filename hint must not be silently parsed as CSV."""
    stream = BytesIO(payload)
    stream.seek(2)
    with pytest.raises(FormatError):
        MessyWorkbook(stream, filename="export.xls")
    assert not stream.closed and stream.tell() == 2


def test_single_column_csv_preserves_embedded_nul_bytes():
    """Single-column CSV data containing literal NUL bytes is never truncated."""
    raw = b"Payload\nfoo\x00bar\nbaz\x00qux\n"
    df = CSVHandler().parse(BytesIO(raw), None, ParseOptions())
    assert df["Payload"].tolist() == ["foo\x00bar", "baz\x00qux"]


def test_raw_csv_with_single_cell_banner_keeps_all_table_columns(tmp_path):
    """_raw_csv on a CSV with a 1-cell banner line preserves all multi-column table fields."""
    path = tmp_path / "banner.csv"
    path.write_text("Sales Report\nName,Amount,Qty\nAlice,100,2\nBob,200,3\n", encoding="utf-8")
    raw = CSVHandler().parse(path, None, ParseOptions(_raw_csv=True, header_rows=0))
    assert raw.shape == (4, 3)
    assert raw.iloc[1].tolist() == ["Name", "Amount", "Qty"]
    assert raw.iloc[2].tolist() == ["Alice", "100", "2"]


@pytest.mark.parametrize("filename", ["upload_no_ext", "upload.tmp"])
def test_extensionless_and_non_xlsx_disk_ooxml_paths_work_everywhere(tmp_path, filename):
    """Disk OOXML files without an .xlsx suffix work across Calamine, openpyxl fallback, and get_cell."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Amount", "Double"])
    ws.append(["Alpha", 10, "=B2*2"])
    path = tmp_path / filename
    wb.save(path)
    wb.close()

    info = analyze_structure(path)
    assert info.header_row == 1
    df = read_excel(path, evaluate_formulas=False)
    assert df["double"].tolist() == ["=B2*2"]
    with MessyWorkbook(path) as book:
        assert book.get_cell("Sheet", 2, 1).value == "Alpha"


def test_omitted_row_r_attribute_places_cells_on_actual_row():
    """Omitted <row r> attributes honor explicit <c r> row coordinates in window and openpyxl readers."""
    wb = openpyxl.Workbook()
    wb.active["A1"] = "H1"
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    sheet_xml = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b"<sheetData>"
        b'<row><c r="A1" t="inlineStr"><is><t>H1</t></is></c><c r="B1" t="inlineStr"><is><t>H2</t></is></c></row>'
        b'<row><c r="A5" t="inlineStr"><is><t>Row5A</t></is></c><c r="B5" t="inlineStr"><is><t>Row5B</t></is></c></row>'
        b"</sheetData></worksheet>"
    )
    out = BytesIO()
    with ZipFile(BytesIO(buf.getvalue())) as src, ZipFile(out, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            dst.writestr(name, sheet_xml if name == "xl/worksheets/sheet1.xml" else src.read(name))
    out.seek(0)

    opts = ParseOptions(cell_range="A4:B5", header_rows=0)
    window_df = XLSXHandler().parse(out, "Sheet", opts)
    with SourceHandle(out) as handle:
        xml_df = XLSXHandler()._parse_openpyxl(handle, "Sheet", opts)
    pd.testing.assert_frame_equal(window_df, xml_df, check_exact=True)
    assert pd.isna(window_df.iloc[0, 0])
    assert window_df.iloc[1].tolist() == ["Row5A", "Row5B"]


def test_structure_analyzer_handles_consecutive_explicit_empty_strings_and_dense_27_cols():
    """Consecutive explicit empty-string cells do not raise IndexError; dense 27-col sheets stay native."""
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    empty_xml = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b"<sheetData>"
        b'<row r="1"><c r="A1" t="inlineStr"><is><t></t></is></c></row>'
        b'<row r="2"><c r="A2" t="inlineStr"><is><t></t></is></c></row>'
        b"</sheetData></worksheet>"
    )
    empty_buf = BytesIO()
    with ZipFile(BytesIO(buf.getvalue())) as src, ZipFile(empty_buf, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            dst.writestr(name, empty_xml if name == "xl/worksheets/sheet1.xml" else src.read(name))
    empty_buf.seek(0)
    info = analyze_structure(empty_buf)
    assert info.is_empty is True

    # Dense 27-column (AA) x 205-row sheet must not falsely classify as sparse
    wide = openpyxl.Workbook(write_only=True)
    ws = wide.create_sheet("Dense27")
    ws.append([f"Col{i}" for i in range(27)])
    for r in range(205):
        ws.append([f"val_{r}_{c}" for c in range(27)])
    wide_buf = BytesIO()
    wide.save(wide_buf)
    wide.close()
    wide_buf.seek(0)
    with ZipFile(wide_buf) as archive:
        sparse, _ = StructureAnalyzer()._inspect_xml(archive, "xl/worksheets/sheet1.xml")
    assert sparse is False


def test_strict_ooxml_workbook_reads_cleanly():
    """Strict OOXML namespace workbooks (purl.oclc.org) parse through read_excel and analyze_structure."""
    strict_main = b"http://purl.oclc.org/ooxml/spreadsheetml/main"
    strict_rel = b"http://purl.oclc.org/ooxml/officeDocument/relationships"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "StrictData"
    ws.append(["Name", "Value"])
    ws.append(["Alpha", 10])
    ws.append(["Beta", 20])
    buf = BytesIO()
    wb.save(buf)
    wb.close()

    strict_buf = BytesIO()
    with ZipFile(BytesIO(buf.getvalue())) as src, ZipFile(strict_buf, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            data = data.replace(
                b"http://schemas.openxmlformats.org/spreadsheetml/2006/main", strict_main
            )
            data = data.replace(
                b"http://schemas.openxmlformats.org/officeDocument/2006/relationships", strict_rel
            )
            dst.writestr(name, data)
    strict_buf.seek(0)

    assert formula_cache_counts(strict_buf) == {"StrictData": (0, 0)}
    info = analyze_structure(strict_buf, "StrictData")
    assert info.header_row == 1
    df = read_excel(strict_buf, "StrictData")
    assert df.to_dict("list") == {"name": ["Alpha", "Beta"], "value": [10, 20]}


def test_workbook_with_chartsheet_does_not_crash_bulk_or_openpyxl_reads(tmp_path):
    """A workbook containing a chartsheet skips/empties the chartsheet while reading data tabs cleanly."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Item", "Qty"])
    ws.append(["Widget", 5])
    wb.create_chartsheet(title="SalesChart")
    path = tmp_path / "with_chartsheet.xlsx"
    wb.save(path)
    wb.close()

    # read_all_sheets parses Data and cleanly ignores SalesChart
    frames = read_all_sheets(path)
    assert list(frames) == ["Data"]
    assert frames["Data"].to_dict("list") == {"item": ["Widget"], "qty": [5]}

    # Direct openpyxl fallback on Data also works without openpyxl read_chartsheet crash
    df = read_excel(path, sheet="Data", evaluate_formulas=False)
    assert df.to_dict("list") == {"item": ["Widget"], "qty": [5]}


def test_openpyxl_fallback_sheet_none_reads_first_tab_not_active_tab():
    """sheet=None on openpyxl fallback reads tab 0 (matching Calamine), even when tab 2 is active."""
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "First"
    ws1.append(["ColA"])
    ws1.append(["from_first"])
    ws2 = wb.create_sheet("Second")
    ws2.append(["ColB"])
    ws2.append(["from_second"])
    wb.active = 1  # Make Second the active sheet
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)

    with SourceHandle(buf) as handle:
        df = XLSXHandler()._parse_openpyxl(handle, None, ParseOptions())
    assert df.to_dict("list") == {"ColA": ["from_first"]}


def test_closed_workbook_refuses_reopen_and_keeps_metadata_readable(sample_xlsx):
    """After close(), get_cell/to_dataframe/get_structure raise ValueError without reopening FDs."""
    wb = MessyWorkbook(sample_xlsx)
    names = wb.sheet_names
    wb.close()

    assert wb.sheet_names == names
    assert wb.file_path == sample_xlsx
    assert wb.format_type == "xlsx"
    with pytest.raises(ValueError, match="closed"):
        wb.get_cell("Data", 1, 1)
    with pytest.raises(ValueError, match="closed"):
        wb.to_dataframe("Data")
    with pytest.raises(ValueError, match="closed"):
        wb.get_structure("Data")
    assert wb._wb is None and wb._cached_wb is None


def test_nested_share_workbook_multisheet_empty_selection_and_exception_pickle(
    sample_xlsx, tmp_path
):
    """Nested share_workbook isolates foreign workbooks; sheets=[] selects none; pickle preserves message."""
    other_path = tmp_path / "other.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["K", "V"])
    wb.active.append(["x", 1])
    wb.save(other_path)
    wb.close()

    # Outer share_workbook bound to other_path must not leak or lose its handle when a nested
    # MessyWorkbook(sample_xlsx) initializes inside it.
    with share_workbook(), MessyWorkbook(other_path) as outer_wb:
        outer = _active_book.get()
        assert outer is not None and outer.source is outer_wb._source_handle
        with MessyWorkbook(sample_xlsx) as inner_wb:
            assert inner_wb.sheet_names == ["Data"]
            assert outer.source is outer_wb._source_handle
        assert _active_book.get() is outer
        assert outer.source is outer_wb._source_handle

    # MultiSheetOptions(sheets=[]) selects 0 sheets (distinct from sheets=None)
    parser = MultiSheetParser(sample_xlsx, MultiSheetOptions(sheets=[]))
    assert parser.parse_all() == {}
    with parser.open_views() as views:
        assert list(views) == []

    # UnsupportedFunctionError pickle round-trip does not duplicate prefix
    err = UnsupportedFunctionError("WEBSERVICE", cell_ref="B2")
    restored = pickle.loads(pickle.dumps(err))
    restored2 = pickle.loads(pickle.dumps(restored))
    assert restored.message == "Unsupported function: WEBSERVICE"
    assert restored2.message == "Unsupported function: WEBSERVICE"
    assert restored2.function_name == "WEBSERVICE"
    assert restored2.context["cell_ref"] == "B2"
