"""Permanent regression contracts for all defects uncovered by the 5-auditor post-Slice-7 review."""

from __future__ import annotations

import datetime as dt
from decimal import Decimal
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
import openpyxl
import pandas as pd
import pyarrow as pa
import pytest
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from messy_xlsx import (
    CircularReferenceError,
    CircularRefStrategy,
    FormatError,
    FormulaConfig,
    FormulaEvaluationMode,
    MessyWorkbook,
    StructureError,
    UnsupportedFunctionError,
    analyze_structure,
    read_excel,
)
from messy_xlsx._worksheet import share_workbook
from messy_xlsx.detection.locale_detector import LocaleDetector
from messy_xlsx.detection.structure_analyzer import StructureAnalyzer
from messy_xlsx.normalization.dates import DateNormalizer, is_date_column_name
from messy_xlsx.normalization.missing_values import MissingValueHandler
from messy_xlsx.normalization.numbers import NumberNormalizer
from messy_xlsx.normalization.pipeline import NormalizationPipeline
from messy_xlsx.normalization.type_coercion import TypeCoercionNormalizer
from messy_xlsx.parsing import CSVHandler, ParseOptions, XLSHandler

pytestmark = pytest.mark.contract


def _replace_zip_part(base_bytes: bytes, target: str, payload: bytes) -> BytesIO:
    out = BytesIO()
    with ZipFile(BytesIO(base_bytes)) as src, ZipFile(out, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            dst.writestr(name, payload if name == target else src.read(name))
    out.seek(0)
    return out


def _minimal_xlsx_bytes() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Amount"])
    ws.append(["Alpha", 10])
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


# ============================================================================
# 1. OOXML Security, Grid-OOM & Lifecycle Regressions
# ============================================================================


def test_ooxml_inspect_xml_catches_whitespace_omitted_row_r_and_distant_empty_string():
    """Expat-based _inspect_xml catches whitespace/omitted-row OOM bypasses and distant empty cells."""
    base = _minimal_xlsx_bytes()

    # Bypass 1: newline/spaces around r="..." at XFD1048576
    ws_xml = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<dimension ref="A1:A1"/><sheetData>'
        b'<row\nr = "1"><c r="A1"><v>1</v></c></row>'
        b'<row\nr = "1048576"><c\nr = "XFD1048576"><v>2</v></c></row>'
        b"</sheetData></worksheet>"
    )
    buf1 = _replace_zip_part(base, "xl/worksheets/sheet1.xml", ws_xml)
    with ZipFile(buf1) as archive:
        sparse, _ = StructureAnalyzer()._inspect_xml(archive, "xl/worksheets/sheet1.xml")
    assert sparse is True
    buf1.seek(0)
    with pytest.raises(FormatError):
        read_excel(buf1)

    # Bypass 2: distant empty-string inlineStr at XFD1048576 must not bypass calamine_sheet guard
    empty_far = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<dimension ref="A1:XFD1048576"/><sheetData>'
        b'<row r="1"><c r="A1"><v>1</v></c></row>'
        b'<row r="1048576"><c r="XFD1048576" t="inlineStr"><is><t></t></is></c></row>'
        b"</sheetData></worksheet>"
    )
    buf2 = _replace_zip_part(base, "xl/worksheets/sheet1.xml", empty_far)
    with pytest.raises(FormatError):
        read_excel(buf2)

    # Overflowing row index raises FormatError, never raw OverflowError
    overflow_xml = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1e309"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'
    )
    buf3 = _replace_zip_part(base, "xl/worksheets/sheet1.xml", overflow_xml)
    with pytest.raises(FormatError):
        read_excel(buf3, auto_detect=False)


@pytest.mark.parametrize(
    ("part", "dtd_prefix"),
    [
        ("[Content_Types].xml", b'<!DOCTYPE Types [<!ATTLIST Override dummy CDATA "1">]>'),
        ("xl/workbook.xml", b'<!DOCTYPE workbook [<!ATTLIST sheet state CDATA "hidden">]>'),
        ("xl/styles.xml", b'<!DOCTYPE styleSheet [<!ATTLIST xf dummy CDATA "1">]>'),
        ("xl/worksheets/sheet1.xml", b'<!DOCTYPE worksheet [<!ATTLIST row hidden CDATA "1">]>'),
    ],
)
def test_dtd_in_any_ooxml_part_rejected_across_all_readers(part, dtd_prefix):
    """DTD declarations in metadata or worksheet XML are blocked across read_excel and get_cell."""
    base = _minimal_xlsx_bytes()
    with ZipFile(BytesIO(base)) as zf:
        orig = zf.read(part)
    # Insert DTD right after XML declaration (if any)
    idx = orig.find(b"?>")
    injected = (orig[: idx + 2] + dtd_prefix + orig[idx + 2 :]) if idx >= 0 else dtd_prefix + orig
    poisoned = _replace_zip_part(base, part, injected)

    with pytest.raises((FormatError, StructureError, ValueError)):
        read_excel(poisoned, auto_detect=False)
    poisoned.seek(0)
    with pytest.raises((FormatError, StructureError, ValueError)), MessyWorkbook(poisoned) as wb:
        wb.get_cell("Sheet", 1, 1)


def test_read_only_false_get_cell_rejects_full_sheet_merge_bomb():
    """MessyWorkbook.get_cell() rejects full-sheet <mergeCell> before openpyxl allocates MergedCells."""
    base = _minimal_xlsx_bytes()
    merge_bomb = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
        b'<mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells>'
        b"</worksheet>"
    )
    buf = _replace_zip_part(base, "xl/worksheets/sheet1.xml", merge_bomb)
    with MessyWorkbook(buf) as wb, pytest.raises((FormatError, ValueError)) as caught:
        wb.get_cell("Sheet", 1, 1)
    assert "grid limit" in str(caught.value) or "grid limit" in str(caught.value.__cause__)


def test_closed_workbook_blocks_sheet_table_enter_and_shared_native_reopen(tmp_path):
    """After close(), sheet/table/enter/share_workbook reads all raise ValueError without reopening."""
    path = tmp_path / "closed.xlsx"
    path.write_bytes(_minimal_xlsx_bytes())

    with share_workbook():
        wb = MessyWorkbook(path)
        sheet = wb.get_sheet("Sheet")
        (table,) = sheet.tables
        wb.close()

        with pytest.raises(ValueError, match="closed"):
            sheet.to_dataframe()
        with pytest.raises(ValueError, match="closed"):
            table.to_dataframe()
        with pytest.raises(ValueError, match="closed"), wb:
            pass


def test_chartsheet_and_strict_ooxml_without_dimension_and_csv_empty_quoted_row():
    """Chartsheet fallback/get_cell, Strict OOXML without <dimension>, and CSV empty quoted rows work."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["K", "V"])
    ws.append(["a", 1])
    wb.create_chartsheet(title="ChartTab")
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)

    assert read_excel(buf, sheet="ChartTab", auto_detect=False).empty
    buf.seek(0)
    with MessyWorkbook(buf) as book, pytest.raises(FormatError, match="not a worksheet"):
        book.get_cell("ChartTab", 1, 1)

    # Strict OOXML without <dimension>
    strict_main = b"http://purl.oclc.org/ooxml/spreadsheetml/main"
    strict_rel = b"http://purl.oclc.org/ooxml/officeDocument/relationships"
    base = _minimal_xlsx_bytes()
    strict_buf = BytesIO()
    with ZipFile(BytesIO(base)) as src, ZipFile(strict_buf, "w", ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            data = data.replace(
                b"http://schemas.openxmlformats.org/spreadsheetml/2006/main", strict_main
            ).replace(b"http://schemas.openxmlformats.org/officeDocument/relationships", strict_rel)
            if name == "xl/worksheets/sheet1.xml":
                import re

                data = re.sub(rb"<dimension[^>]*/?>", b"", data)
            dst.writestr(name, data)
    strict_buf.seek(0)
    assert analyze_structure(strict_buf).header_row == 1
    assert read_excel(strict_buf).to_dict("list") == {"name": ["Alpha"], "amount": [10]}

    # Single-column CSV preserves explicit empty quoted row ""
    csv_raw = b'Payload\n"alpha"\n""\n"beta"\n'
    df = CSVHandler().parse(BytesIO(csv_raw), None, ParseOptions())
    assert len(df) == 3
    assert df["Payload"].iloc[0] == "alpha"
    assert pd.isna(df["Payload"].iloc[1])
    assert df["Payload"].iloc[2] == "beta"


# ============================================================================
# 2. Normalization, Locale & PyArrow Coercion Regressions
# ============================================================================


def test_numbers_reject_malformed_separators_interior_currency_and_huge_ints():
    """Block 10x-1000x malformed thousands, interior currency stripping, and handle NBSP + huge ints."""
    eu = NumberNormalizer(",", ".")
    for bad in (
        ["2024.01", "2024.02"],
        ["1234.567", "2345.678"],
        ["1,234.56", "2,345.67"],
        ["1.2,34", "3.4,56"],
        [".5", ".25"],
        ["01.234", "02.345"],
    ):
        out = eu.normalize(pd.DataFrame({"v": bad}))
        assert not pd.api.types.is_numeric_dtype(out["v"]), f"corrupted {bad}: {out['v'].tolist()}"

    # Auto mode blocks single-sep garbage and interior currency
    auto = NumberNormalizer()
    for bad in ([",5", ",25"], ["$100", "$200", "10$20"], ["100 kr", "200 kr", "10kr20"]):
        out = auto.normalize(pd.DataFrame({"v": bad}))
        assert not pd.api.types.is_numeric_dtype(out["v"]), f"corrupted {bad}: {out['v'].tolist()}"

    # Unicode NBSP thousands separator detected and parsed cleanly
    assert (
        LocaleDetector().detect_from_samples(["1\xa0234,56 €", "2\xa0345,67 €"]).locale == "de_DE"
    )
    nbsp_out = auto.normalize(pd.DataFrame({"v": ["1\xa0234,56 €", "2\xa0345,67 €"]}))
    assert nbsp_out["v"].tolist() == [1234.56, 2345.67]

    # Huge Python ints (>= 10**309) do not crash with OverflowError
    huge_df = pd.DataFrame({"v": pd.Series([10**400, "100"], dtype=object)})
    huge_out = auto.normalize(huge_df)
    assert len(huge_out) == 2


def test_dates_header_precision_tz_time_only_and_complex_guard():
    """Financial/duration headers stay numeric; tz/comma time-only stays text; complex doesn't crash."""
    for non_date in (
        "amount_due",
        "balance_due",
        "total_due",
        "balance_end",
        "odometer_start",
        "is_expired",
        "is_updated",
        "cpu_time",
        "query_time",
        "changeover_time",
        "flight_time",
    ):
        assert not is_date_column_name(non_date), non_date

    for real_date in (
        "deleted_at",
        "shipped_at",
        "paid_at",
        "ordered_on",
        "shipped_on",
        "birthdate",
        "birthday",
        "Date (UTC)",
        "Order Date (YYYY-MM-DD)",
        "Date of Birth",
        "Date Shipped",
        "date1",
        "startDate1",
        "createdAt2",
    ):
        assert is_date_column_name(real_date), real_date

    pipe = NormalizationPipeline()
    df = pd.DataFrame(
        {
            "amount_due": ["$25,000", "$30,000", "$45,000"],
            "balance_due": [20000, 35000, 50000],
            "cpu_time": [25000, 30000, 45000],
            "event_time": ["14:30:00+0200", "09:15:00+0200", "16:45:00+0200"],
            "comma_time": ["14:30:00,1234", "09:15:00,5678", "16:45:00,9012"],
            "complex_date": [1 + 2j, 3 + 4j, 5 + 6j],
        }
    )
    out = pipe.normalize(df)
    assert out["amount_due"].tolist() == [25000, 30000, 45000]
    assert out["balance_due"].tolist() == [20000, 35000, 50000]
    assert out["cpu_time"].tolist() == [25000, 30000, 45000]
    assert not pd.api.types.is_datetime64_any_dtype(out["event_time"])
    assert not pd.api.types.is_datetime64_any_dtype(out["comma_time"])
    assert pa.Table.from_pandas(out).num_rows == 3


def test_pyarrow_coercion_uint64_nulls_np_uint64_categoricals_and_string_view_without_whitespace():
    """Fix uint64+NA float rounding, np.uint64, PyArrow-hostile Categoricals, and string_view."""
    coercer = TypeCoercionNormalizer()
    df = pd.DataFrame(
        {
            "arrow_u64": pd.Series([2**63 + 5, pd.NA], dtype=pd.ArrowDtype(pa.uint64())),
            "obj_u64": pd.Series([np.uint64(2**63 + 5), 1], dtype=object),
            "cat_dt": pd.Categorical([dt.date(2024, 1, 1), dt.datetime(2024, 1, 1, 12, 0)]),
            "cat_dec": pd.Categorical([Decimal("1.5"), Decimal("Infinity")]),
            "sv": pd.Series(["alpha", "NA"], dtype=pd.ArrowDtype(pa.string_view())),
        }
    )
    out = coercer.normalize(df)
    tbl = pa.Table.from_pandas(out)
    tbl.validate(full=True)
    assert tbl.to_pandas().shape == (2, 5)

    # string_view must also work when whitespace step is skipped across every normalizer
    sv_df = pd.DataFrame({"txt": pd.Series(["alpha", "NA"], dtype=pd.ArrowDtype(pa.string_view()))})
    assert MissingValueHandler().normalize(sv_df)["txt"].tolist() == ["alpha"]
    assert NumberNormalizer().normalize(sv_df).shape == (2, 1)
    assert DateNormalizer().normalize(sv_df).shape == (2, 1)
    assert NormalizationPipeline().normalize(sv_df, skip_steps=["whitespace"])["txt"].tolist() == [
        "alpha"
    ]


# ============================================================================
# 3. FormulaEngine & Direct xlrd Regressions
# ============================================================================


def test_formulas_defined_name_uncompilable_in_sum_cyclic_array_and_internal_name_collision(
    tmp_path,
):
    """DefinedName doesn't false-cycle; DataTable in SUM stays unsupported; workbook.xlsx blocked."""
    pytest.importorskip("formulas")
    path = tmp_path / "edge_formulas.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "=2+2"
    ws["A2"] = DataTableFormula(ref="A2:A2", r1="A1")
    ws["B1"] = "=SUM(A1:A2)"
    ws["C1"] = "='[workbook.xlsx]Sheet'!A1"
    wb.defined_names.add(DefinedName("MY_VAL", attr_text="Sheet!$A$1"))
    ws2 = wb.create_sheet("ArrCycle")
    ws2["A1"] = ArrayFormula("A1:A2", "=B1:B2+1")
    ws2["B1"] = ArrayFormula("B1:B2", "=A1:A2+1")
    wb.save(path)
    wb.close()

    cfg = FormulaConfig(
        mode=FormulaEvaluationMode.ALWAYS_EVALUATE,
        circular_strategy=CircularRefStrategy.ERROR,
        raise_on_unsupported=True,
    )
    with MessyWorkbook(path, formula_config=cfg) as book:
        assert book.get_cell("Sheet", 1, 1).value == pytest.approx(4.0)
        with pytest.raises(UnsupportedFunctionError):
            book.get_cell("Sheet", 2, 1)
        assert book.get_cell("Sheet", 1, 3).value == "#REF!"
        with pytest.raises(CircularReferenceError):
            book.get_cell("ArrCycle", 1, 1)


def test_direct_xlrd_parity_non_string_headers_dedup_empty_footer_and_numeric_na(
    tmp_path, monkeypatch
):
    """Direct xlrd matches Calamine on non-string/collision headers, header_rows=2, and numeric NA."""
    xlwt = pytest.importorskip("xlwt")
    pytest.importorskip("xlrd")

    wb = xlwt.Workbook()
    ws = wb.add_sheet("Edge")
    ws.write(0, 0, "A")
    ws.write(0, 1, "A")
    ws.write(0, 2, "A.1")
    ws.write(0, 3, 100)
    ws.write(1, 0, -999)
    ws.write(1, 1, 10)
    ws.write(1, 2, 20)
    ws.write(1, 3, 30)
    path = tmp_path / "edge.xls"
    wb.save(str(path))

    handler = XLSHandler()
    opts = ParseOptions(header_rows=1, na_values=["-999"])
    native = handler.parse(path, "Edge", opts)

    def fail_calamine(*_a, **_kw):
        raise ValueError("force xlrd")

    with monkeypatch.context() as mp:
        mp.setattr(pd, "ExcelFile", fail_calamine)
        direct = handler.parse(path, "Edge", opts)
        empty_h0 = handler.parse(path, "Edge", ParseOptions(header_rows=0, skip_footer=2))

    pd.testing.assert_frame_equal(native, direct, check_exact=True)
    assert list(empty_h0.columns) == ["col_0", "col_1", "col_2", "col_3"]
    assert len(empty_h0) == 0
