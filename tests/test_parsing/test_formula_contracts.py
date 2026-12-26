"""Saved OOXML results and shared expressions through the public readers."""

from io import BytesIO
from zipfile import ZipFile

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import (
    FormulaConfig,
    FormulaEvaluationMode,
    MessyWorkbook,
    SheetConfig,
    formula_cache_counts,
    read_excel,
)

pytestmark = pytest.mark.contract

# Excel stores one expression for a shared range but each cell has its own
# result. This example includes both an absent <v> and an empty <v/>.
_ORDERS = """<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:E5"/>
<sheetData>
 <row r="1">
  <c r="A1" t="inlineStr"><is><t>Units</t></is></c>
  <c r="B1" t="inlineStr"><is><t>Total</t></is></c>
  <c r="C1" t="inlineStr"><is><t>Positive</t></is></c>
  <c r="D1" t="inlineStr"><is><t>Label</t></is></c>
  <c r="E1" t="inlineStr"><is><t>Failure</t></is></c>
 </row>
 <row r="2">
  <c r="A2"><v>0</v></c>
  <c r="B2"><f t="shared" ref="B2:B5" si="3">$A2*'Rates ''24'!$B$2</f><v>0</v></c>
  <c r="C2" t="b"><f>A2&gt;0</f><v>0</v></c>
  <c r="D2" t="str"><f>"#N/A"</f><v>#N/A</v></c>
  <c r="E2" t="e"><f>NA()</f><v>#N/A</v></c>
 </row>
 <row r="3" hidden="1">
  <c r="A3"><v>2</v></c>
  <c r="B3"><f t="shared" si="3"/><v>6</v></c>
  <c r="C3" t="b"><f>A3&gt;0</f><v/></c>
  <c r="D3" t="str"><f>TEXT(A3,"0000")</f><v>0002</v></c>
 </row>
 <row r="4">
  <c r="A4"><v>4</v></c>
  <c r="B4"><f t="shared" si="3"/></c>
 </row>
 <row r="5">
  <c r="A5"><v>7</v></c>
  <c r="B5"><f t="shared" si="3"/><v>21</v></c>
  <c r="C5" t="b"><f>A5&gt;0</f><v>1</v></c>
 </row>
</sheetData>
</worksheet>"""


@pytest.fixture
def formula_book():
    template, result = BytesIO(), BytesIO()
    book = openpyxl.Workbook()
    book.active.title = "Orders"
    rates = book.create_sheet("Rates '24")
    rates["B2"] = 3
    rates["C2"] = "=literal"
    rates["C2"].data_type = "s"
    book.create_sheet("Summary")["A1"] = "=SUM(Orders!B2:B5)"
    book.save(template)
    book.close()
    with ZipFile(template) as src, ZipFile(result, "w") as dst:
        for part in src.namelist():
            dst.writestr(part, _ORDERS if part == "xl/worksheets/sheet1.xml" else src.read(part))
    result.seek(7)
    return result


def test_diagnostics_count_physical_rows_including_hidden_shared_followers(formula_book):
    # Row 3 contributes once to each total. Rows 2 and 5 are fully cached,
    # and row 4 has only a shared follower with no saved value.
    assert list(formula_cache_counts(formula_book).items()) == [
        ("Orders", (3, 2)),
        ("Rates '24", (0, 0)),
        ("Summary", (0, 1)),
    ]
    assert list(formula_cache_counts(formula_book, ["Summary", "Orders"]).items()) == [
        ("Orders", (3, 2)),
        ("Summary", (0, 1)),
    ]
    visible = read_excel(formula_book, sheet="Orders", normalize=False)
    assert visible["units"].tolist() == [0, 4, 7]
    assert visible["total"].isna().tolist() == [False, True, False]
    assert visible["total"].dropna().tolist() == [0, 21]
    assert not formula_book.closed and formula_book.tell() == 7


@pytest.mark.parametrize(
    "mode", [FormulaEvaluationMode.CACHED_ONLY, FormulaEvaluationMode.DISABLED]
)
def test_shared_formulas_translate_even_when_anchor_is_outside_range(formula_book, mode):
    expected = [f"=$A{row}*'Rates ''24'!$B$2" for row in range(2, 6)]
    with MessyWorkbook(formula_book, formula_config=FormulaConfig(mode=mode)) as book:
        cells = [row[0] for row in book.get_sheet("Orders")["B2:B5"]]
        assert [cell.formula for cell in cells] == expected
        values = expected if mode == FormulaEvaluationMode.DISABLED else [0, 6, None, 21]
        assert [cell.value for cell in cells] == values
        assert [cell.is_hidden for cell in cells] == [False, True, False, False]
        config = SheetConfig(
            cell_range="B3:B5",
            auto_detect=False,
            header_rows=0,
            normalize=False,
            include_hidden=True,
            evaluate_formulas=False,
        )
        expressions = book.to_dataframe("Orders", config=config)
    assert expressions.values.tolist() == [[expression] for expression in expected[1:]]
    assert not formula_book.closed and formula_book.tell() == 7


@pytest.mark.parametrize("bounds", [None, "A1:E5"])
def test_saved_boolean_text_and_error_are_distinct(formula_book, bounds):
    config = SheetConfig(auto_detect=False, normalize=False, include_hidden=True, cell_range=bounds)
    with MessyWorkbook(
        formula_book, formula_config=FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)
    ) as book:
        frame = book.to_dataframe("Orders", config=config)
        assert book.get_cell_by_ref("Orders!C2").value is False
        assert book.get_cell_by_ref("Orders!C5").value is True
        failure = book.get_cell_by_ref("Orders!E2")
        assert failure.is_error and failure.value == "#N/A" and failure.formula == "=NA()"
        text = book.get_cell_by_ref("Orders!D2")
        assert text.value == failure.value and text.formula == '="#N/A"'
        assert text.data_type == "text" and not text.is_error
        assert book.get_cell_by_ref("Orders!D3").value == "0002"
    assert frame["positive"].dropna().tolist() == [False, True]
    assert frame["positive"].isna().tolist() == [False, True, True, False]
    assert frame["label"].dropna().tolist() == ["#N/A", "0002"]
    assert pd.isna(frame.at[0, "failure"])
    assert not formula_book.closed and formula_book.tell() == 7


def test_evaluated_formula_can_change_the_result_type(formula_book, monkeypatch):
    with MessyWorkbook(
        formula_book, formula_config=FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE)
    ) as book:

        def evaluate(sheet, row, col, cached):
            return {4: "#REF!", 5: 17}[col]

        monkeypatch.setattr(book._formula_engine, "evaluate", evaluate)
        assert book.get_cell_by_ref("Orders!D2").is_error
        number = book.get_cell_by_ref("Orders!E2")
        assert not number.is_error and number.value == 17 and number.data_type == "number"


def test_all_seven_excel_error_codes_distinguished_from_literal_strings():
    """All 7 OOXML t='e' cached error tokens set is_error and read as NaN, unlike literal strings."""
    errors = ["#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"]
    rows_xml = [
        '<row r="1">'
        '<c r="A1" t="inlineStr"><is><t>Code</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>ErrorCell</t></is></c>'
        '<c r="C1" t="inlineStr"><is><t>LiteralCell</t></is></c>'
        "</row>"
    ]
    for idx, token in enumerate(errors, start=2):
        rows_xml.append(
            f'<row r="{idx}">'
            f'<c r="A{idx}" t="inlineStr"><is><t>case_{idx}</t></is></c>'
            f'<c r="B{idx}" t="e"><f>ERR()</f><v>{token}</v></c>'
            f'<c r="C{idx}" t="str"><f>&quot;{token}&quot;</f><v>{token}</v></c>'
            f"</row>"
        )
    sheet_xml = (
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:C{len(errors) + 1}"/><sheetData>{"".join(rows_xml)}</sheetData>'
        "</worksheet>"
    )
    template, result = BytesIO(), BytesIO()
    book = openpyxl.Workbook()
    book.save(template)
    book.close()
    with ZipFile(template) as src, ZipFile(result, "w") as dst:
        for part in src.namelist():
            dst.writestr(part, sheet_xml if part == "xl/worksheets/sheet1.xml" else src.read(part))
    result.seek(0)

    with MessyWorkbook(
        result, formula_config=FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)
    ) as wb:
        for idx, token in enumerate(errors, start=2):
            err_cell = wb.get_cell("Sheet", idx, 2)
            lit_cell = wb.get_cell("Sheet", idx, 3)
            assert err_cell.is_error is True
            assert err_cell.value == token
            assert err_cell.formula == "=ERR()"
            assert lit_cell.is_error is False
            assert lit_cell.value == token
            assert lit_cell.data_type == "text"
        df = wb.to_dataframe(config=SheetConfig(auto_detect=False, normalize=False))
    assert df["error_cell"].isna().all()
    assert df["literal_cell"].tolist() == errors


def test_2d_shared_formula_and_cached_date_formula_result():
    """2D shared formulas translate across both rows and columns; cached date formulas yield datetimes."""
    from datetime import datetime

    # 45702 = 2025-02-14 in 1900 Excel serial calendar
    template, result = BytesIO(), BytesIO()
    book = openpyxl.Workbook()
    ws = book.active
    ws["A1"] = "DateCol"
    ws["A2"] = datetime(2025, 2, 14)
    ws["A2"].number_format = "yyyy-mm-dd"
    book.save(template)
    book.close()

    # Read style index used for A2 so our cached date formula reuses the exact date style
    with ZipFile(template) as src:
        orig_xml = src.read("xl/worksheets/sheet1.xml").decode()
    import re

    style_match = re.search(r'<c r="A2" s="(\d+)"', orig_xml)
    assert style_match is not None
    date_style = style_match.group(1)

    custom_xml = (
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<dimension ref="A1:D4"/><sheetData>'
        '<row r="1">'
        '<c r="A1" t="inlineStr"><is><t>DateCol</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>C1</t></is></c>'
        '<c r="C1" t="inlineStr"><is><t>C2</t></is></c>'
        '<c r="D1" t="inlineStr"><is><t>C3</t></is></c>'
        "</row>"
        f'<row r="2">'
        f'<c r="A2" s="{date_style}"><f>DATE(2025,2,14)</f><v>45702</v></c>'
        f'<c r="B2"><f t="shared" ref="B2:D4" si="0">A2+1</f><v>10</v></c>'
        f'<c r="C2"><f t="shared" si="0"/><v>20</v></c>'
        f'<c r="D2"><f t="shared" si="0"/><v>30</v></c>'
        f"</row>"
        f'<row r="3">'
        f'<c r="B3"><f t="shared" si="0"/><v>40</v></c>'
        f'<c r="C3"><f t="shared" si="0"/><v>50</v></c>'
        f'<c r="D3"><f t="shared" si="0"/><v>60</v></c>'
        f"</row>"
        f'<row r="4">'
        f'<c r="B4"><f t="shared" si="0"/><v>70</v></c>'
        f'<c r="C4"><f t="shared" si="0"/><v>80</v></c>'
        f'<c r="D4"><f t="shared" si="0"/><v>90</v></c>'
        f"</row>"
        "</sheetData></worksheet>"
    )
    with ZipFile(template) as src, ZipFile(result, "w") as dst:
        for part in src.namelist():
            dst.writestr(part, custom_xml if part == "xl/worksheets/sheet1.xml" else src.read(part))
    result.seek(0)

    with MessyWorkbook(
        result, formula_config=FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)
    ) as wb:
        date_cell = wb.get_cell("Sheet", 2, 1)
        assert date_cell.formula == "=DATE(2025,2,14)"
        assert date_cell.value == datetime(2025, 2, 14)

        assert wb.get_cell("Sheet", 2, 2).formula == "=A2+1"
        assert wb.get_cell("Sheet", 2, 4).formula == "=C2+1"
        assert wb.get_cell("Sheet", 4, 2).formula == "=A4+1"
        assert wb.get_cell("Sheet", 4, 4).formula == "=C4+1"
        assert wb.get_cell("Sheet", 4, 4).value == 90

        df = wb.to_dataframe(config=SheetConfig(auto_detect=False, normalize=False))
    assert df["date_col"].iloc[0] == datetime(2025, 2, 14)
    assert df["c3"].tolist() == [30, 60, 90]
