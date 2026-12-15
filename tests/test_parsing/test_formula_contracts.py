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
