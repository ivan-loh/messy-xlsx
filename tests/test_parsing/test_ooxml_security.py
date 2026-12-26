"""Adversarial OOXML security, DTD/XXE, ReDoS, ZIP-bomb, and OOM-cap contracts."""

from __future__ import annotations

import time
from io import BytesIO
from struct import pack_into
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
import pytest

from messy_xlsx import (
    FormatError,
    StructureError,
    _excel_reader,
    _ooxml,
    _window,
    analyze_structure,
    formula_cache_counts,
    read_excel,
)
from messy_xlsx._source import SourceHandle
from messy_xlsx.parsing import ParseOptions, XLSXHandler

pytestmark = pytest.mark.contract

SHEET = "xl/worksheets/sheet1.xml"


def _simple_xlsx_bytes() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Value"])
    ws.append(["Alpha", 10])
    ws.append(["Beta", 20])
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _rewrite_zip(raw: bytes, edits: dict[str, bytes]) -> BytesIO:
    out = BytesIO()
    with ZipFile(BytesIO(raw)) as src, ZipFile(out, "w", compression=ZIP_DEFLATED) as dst:
        for name in src.namelist():
            dst.writestr(name, edits.get(name, src.read(name)))
    out.seek(3)
    return out


def test_worksheet_dtd_attlist_rejected_across_all_readers():
    """DTD declarations in worksheet XML are rejected on direct, windowed, structure, and formula-count paths."""
    raw = _simple_xlsx_bytes()
    with ZipFile(BytesIO(raw)) as src:
        sheet_xml = src.read(SHEET)
    dtd_xml = b'<!DOCTYPE worksheet [<!ATTLIST row hidden CDATA "1">]>' + sheet_xml
    stream = _rewrite_zip(raw, {SHEET: dtd_xml})

    with pytest.raises((FormatError, StructureError)):
        read_excel(stream)
    with pytest.raises(FormatError):
        read_excel(stream, auto_detect=False, cell_range="A1:B3")
    with pytest.raises(FormatError):
        read_excel(stream, auto_detect=False, include_hidden=True)
    with pytest.raises(FormatError):
        formula_cache_counts(stream)
    with pytest.raises(StructureError):
        analyze_structure(stream)
    assert not stream.closed and stream.tell() == 3


def test_rels_and_shared_strings_dtd_rejected():
    """DTD in workbook rels is rejected; UTF-16 DTD in sharedStrings disqualifies native table mode."""
    raw = _simple_xlsx_bytes()
    with ZipFile(BytesIO(raw)) as src:
        rels = src.read("xl/_rels/workbook.xml.rels")
    bad_rels = _rewrite_zip(raw, {"xl/_rels/workbook.xml.rels": b"<!DOCTYPE Relationships>" + rels})
    with pytest.raises(FormatError):
        formula_cache_counts(bad_rels)

    # UTF-16 encoded sharedStrings with <!DOCTYPE> must not bypass native_table_mode Expat validation
    sst_utf16 = (
        '<?xml version="1.0" encoding="UTF-16"?>'
        "<!DOCTYPE sst>"
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>x</t></si></sst>'
    ).encode("utf-16")
    with ZipFile(BytesIO(raw)) as src:
        ct = src.read("[Content_Types].xml").replace(
            b"</Types>",
            b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
        )
    out = BytesIO()
    with ZipFile(BytesIO(raw)) as src, ZipFile(out, "w") as dst:
        for name in src.namelist():
            dst.writestr(name, ct if name == "[Content_Types].xml" else src.read(name))
        dst.writestr("xl/sharedStrings.xml", sst_utf16)
    out.seek(0)
    with SourceHandle(out) as handle:
        assert _window.native_table_mode(handle) is None


def test_counting_stream_ignores_spoofed_small_zipinfo_file_size(monkeypatch):
    """Oversized decompressed payloads are rejected even when ZipInfo.file_size lies."""
    payload = b"<root>" + b"a" * 512 + b"</root>"

    class _SpoofedZip:
        def getinfo(self, name: str):
            class _Info:
                file_size = 4  # Lie: report tiny size

            return _Info()

        def open(self, name: str, *args, **kwargs):
            return BytesIO(payload)

        def read(self, name: str, *args, **kwargs):
            pytest.fail("Unbounded archive.read() must not be used for bounded metadata parts")

    monkeypatch.setattr(_excel_reader, "_MAX_REPAIR_BYTES", 64)
    with pytest.raises(ValueError, match="repair limit"):
        _excel_reader._part(_SpoofedZip(), "xl/workbook.xml")  # type: ignore[arg-type]


def test_repair_tag_is_linear_on_adversarial_whitespace():
    """Malformed tags with thousands of spaces must fail linearly without ReDoS backtracking."""
    evil = b"<c" + b" " * 25_000 + b"a>"
    start = time.perf_counter()
    result = _ooxml._repair_tag(evil, 2)
    elapsed = time.perf_counter() - start
    assert result is None
    assert elapsed < 0.25, f"Quadratic ReDoS suspected: {elapsed:.3f}s"


def test_repair_tag_handles_xml_backslash_and_quote_variants():
    """Linear attribute scanner treats backslash as literal XML character and compares quote styles."""
    xml_dup = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1" t="n" t=\'n\'><v>1</v></c></row></sheetData></worksheet>'
    )
    repaired = _ooxml._repaired_xml(xml_dup)
    assert b"t='n'" not in repaired and b't="n"' in repaired

    book_xml = (
        b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheets><sheet name="C:\\" sheetId="1" state="visible" state="hidden"/></sheets></workbook>'
    )
    repaired_book = _ooxml._repaired_xml(book_xml)
    assert b'name="C:\\"' in repaired_book
    assert b'state="hidden"' not in repaired_book


def test_sparse_xfd1048576_full_read_blocked_while_bounded_window_succeeds():
    """Full-sheet sparse XFD1048576 raises FormatError without OOM; bounded cell_range still works."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Item", "Qty"])
    ws.append(["Alpha", 10])
    ws["XFD1048576"] = 99
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    raw = buf.getvalue()

    # Auto-detect full read -> bounded rejection (no Rust or Python OOM)
    stream = BytesIO(raw)
    stream.seek(2)
    with pytest.raises(FormatError):
        read_excel(stream)
    assert not stream.closed and stream.tell() == 2

    # Unanalyzed auto_detect=False full read -> bounded rejection before Calamine allocates
    with pytest.raises(FormatError):
        read_excel(BytesIO(raw), auto_detect=False)

    # Lowercase cell ref r="xfd1048576" also blocked
    with ZipFile(BytesIO(raw)) as src:
        lower_xml = src.read(SHEET).replace(b'r="XFD1048576"', b'r="xfd1048576"')
    lower_stream = _rewrite_zip(raw, {SHEET: lower_xml})
    with pytest.raises(FormatError):
        read_excel(lower_stream)

    # Bounded window read on the exact same sparse workbook still succeeds
    window_df = read_excel(BytesIO(raw), auto_detect=False, cell_range="A1:B2")
    assert window_df.to_dict("list") == {"item": ["Alpha"], "qty": [10]}


def test_single_cell_xfd1048576_blocked_without_oom():
    """Single cell at XFD1048576 (ws.height=1, ws.width=1) is rejected before padding 17B cells."""
    wb = openpyxl.Workbook()
    wb.active["XFD1048576"] = 1
    buf = BytesIO()
    wb.save(buf)
    wb.close()

    with pytest.raises(FormatError):
        XLSXHandler().parse(BytesIO(buf.getvalue()), "Sheet", ParseOptions(header_rows=0))


def test_full_sheet_merge_cell_respects_skip_and_blocks_fill_oom():
    """Full-sheet <mergeCell ref='A1:XFD1048576'/> succeeds under skip and raises FormatError under fill."""
    raw = _simple_xlsx_bytes()
    with ZipFile(BytesIO(raw)) as src:
        sheet_xml = src.read(SHEET).replace(
            b"</sheetData>",
            b'</sheetData><mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells>',
        )
    stream = _rewrite_zip(raw, {SHEET: sheet_xml})

    # merge_strategy="skip" does not extend rows to XFD1048576
    skipped = XLSXHandler().parse(stream, "Sheet", ParseOptions(merge_strategy="skip"))
    assert skipped.to_dict("list") == {"Name": ["Alpha", "Beta"], "Value": [10, 20]}

    # merge_strategy="fill" or "first_only" fails fast with FormatError instead of allocating 137 GB
    for strategy in ("fill", "first_only"):
        with pytest.raises(FormatError):
            XLSXHandler().parse(stream, "Sheet", ParseOptions(merge_strategy=strategy))


def test_spoofed_huge_zipinfo_file_size_still_classifies_sparse_sheet():
    """Spoofing ZipInfo.file_size to 0xFFFFFFFF must not trick _inspect_xml into Calamine OOM."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Item"
    ws["XFD200000"] = 42
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    raw = bytearray(buf.getvalue())
    # Patch uncompressed size in central directory for sheet1.xml to 0xFFFFFFFF
    idx = raw.rfind(b"PK\x01\x02")
    while idx >= 0:
        name_len = int.from_bytes(raw[idx + 28 : idx + 30], "little")
        name = bytes(raw[idx + 46 : idx + 46 + name_len])
        if name == SHEET.encode():
            pack_into("<I", raw, idx + 24, 0xFFFFFFFF)
            break
        idx = raw.rfind(b"PK\x01\x02", 0, idx)

    from messy_xlsx.detection.structure_analyzer import StructureAnalyzer

    with ZipFile(BytesIO(raw)) as archive:
        sparse, _ = StructureAnalyzer()._inspect_xml(archive, SHEET)
    assert sparse is True


def test_negative_hidden_col_min_clamped_without_oom():
    """A crafted negative <col min='-100000000' max='2' hidden='1'/> is safely clamped to min=1."""
    raw = _simple_xlsx_bytes()
    with ZipFile(BytesIO(raw)) as src:
        sheet_xml = src.read(SHEET).replace(
            b"<sheetData>",
            b'<cols><col min="-100000000" max="1" hidden="1"/></cols><sheetData>',
        )
    stream = _rewrite_zip(raw, {SHEET: sheet_xml})
    info = analyze_structure(stream)
    assert info.hidden_columns == [1]
    df = read_excel(stream)
    assert list(df.columns) == ["value"]
    assert df["value"].tolist() == [10, 20]
