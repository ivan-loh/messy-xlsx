"""Exercise the public call patterns used by spreadsheet importers."""

import json
from copy import deepcopy

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import (
    FormatError,
    MessyWorkbook,
    SheetConfig,
    SheetError,
    StructureError,
    analyze_structure,
    read_excel,
)
from messy_xlsx.parsing import HandlerRegistry

pytestmark = pytest.mark.contract


def test_quick_read_matches_the_input(sample_xlsx):
    assert read_excel(file_path=str(sample_xlsx), sheet="Data").to_dict("list") == {
        "name": ["Alice", "Bob", "Charlie"],
        "age": [30, 25, 35],
        "city": ["New York", "Los Angeles", "Chicago"],
    }


def test_explicit_selection_and_default_sheet_order(tmp_path):
    path = tmp_path / "several.xlsx"
    source = openpyxl.Workbook()
    source.remove(source.active)
    inputs = {"Zulu": [1, -2, 0], "Δοκιμή": [12, 18], "Alpha": [100]}
    for name, quantities in inputs.items():
        sheet = source.create_sheet(name)
        sheet.append(["Warehouse", "Units"])
        for qty in quantities:
            sheet.append([name, qty])
    source.save(path)
    source.close()

    with MessyWorkbook(path) as book:
        frames = book.to_dataframes()
        assert list(frames) == list(inputs)
        assert book.sheet_names == list(inputs)
        for name, quantities in inputs.items():
            assert frames[name].to_dict("list") == {
                "warehouse": [name] * len(quantities),
                "units": quantities,
            }
            pd.testing.assert_frame_equal(book.to_dataframe(name), frames[name])
        pd.testing.assert_frame_equal(book.to_dataframe(), frames[next(iter(inputs))])


def test_analysis_is_reusable_in_manual_mode(messy_xlsx):
    info = analyze_structure(file_path=messy_xlsx, sheet="Report")
    assert info.suggested_skip_rows == info.header_row - 1 == 3
    config = SheetConfig(
        auto_detect=False, skip_rows=info.suggested_skip_rows, locale=info.detected_locale
    )
    with MessyWorkbook(messy_xlsx) as book:
        actual = book.to_dataframe(config=config)
        pd.testing.assert_frame_equal(actual, book.to_dataframe())
    assert actual["product"].tolist() == ["Widget A", "Widget B", "Grand Total"]
    assert actual.iloc[:2, 1:].values.tolist() == [[1000, 1200], [800, 950]]


def test_cleaning_and_original_cells_coexist(tmp_path):
    path = tmp_path / "payments.xlsx"
    source = openpyxl.Workbook()
    source.active.append(["Name", "Amount", "Date"])
    source.active.append(["  Alice  ", "$1,234.56", "2024-02-29"])
    source.active.append(["Bob", "  NA  ", "2024-03-01"])
    source.save(path)
    source.close()
    with MessyWorkbook(path) as book:
        clean = book.to_dataframe()
        assert clean["name"].tolist() == ["Alice", "Bob"]
        assert clean["amount"].iloc[0] == pytest.approx(1234.56)
        assert pd.isna(clean["amount"].iloc[1])
        assert clean["date"].tolist() == [pd.Timestamp("2024-02-29"), pd.Timestamp("2024-03-01")]
        assert book.get_cell_by_ref("A2").value == "  Alice  "
        assert book.get_sheet()["B2"].value == "$1,234.56"
        assert book.get_cell("Sheet", row=3, col=2).value == "  NA  "


def test_hints_then_sanitization_renaming_and_filters(tmp_path):
    path = tmp_path / "orders.xlsx"
    source = openpyxl.Workbook()
    records = [
        ["0001", "keep", "12.50"],
        ["0002", "void", "0.00"],
        ["0003", "test-only", "-4.25"],
        ["0004", "keep", "-4.00"],
    ]
    source.active.append(["Order ID", "State", "Net Price"])
    for row in records:
        source.active.append(row)
    source.save(path)
    source.close()

    config = SheetConfig(
        type_hints={"Order ID": "VARCHAR"},
        column_renames={"order_id": "key", "state": "status"},
        drop_conditions=[{"column": "status", "value": "void"}],
        drop_regex=r"^test-",
    )
    before = deepcopy(config)
    expected = pd.DataFrame(
        {"key": ["0001", "0004"], "status": ["keep", "keep"], "net_price": [12.5, -4.0]}
    )
    with MessyWorkbook(path, sheet_config=config) as book:
        first = book.to_dataframe()
        pd.testing.assert_frame_equal(first, expected)
        first.iloc[0, 0] = "edited"
        raw = book.get_sheet().to_dataframe(SheetConfig(normalize=False))
        assert raw.values.tolist() == records
        pd.testing.assert_frame_equal(book.to_dataframe(), expected)
    assert config == before


@pytest.mark.parametrize("failure", ["unrecognized_header", "custom_reader"])
def test_continue_after_sheet_error(tmp_path, failure):
    path = tmp_path / "mixed.xlsx"
    source = openpyxl.Workbook()
    source.remove(source.active)
    for index, name in enumerate(["Before", "Problem", "After"]):
        sheet = source.create_sheet(name)
        sheet.append([10, 20] if name == "Problem" else ["Label", "Amount"])
        sheet.append([index, index + 1])
    source.save(path)
    source.close()

    class ClientRegistry(HandlerRegistry):
        def parse(self, file_source, sheet=None, options=None, format_type=None):
            if sheet == "Problem":
                raise FormatError("bad input", detected_format=format_type, sheet=sheet)
            return super().parse(file_source, sheet, options, format_type)

    use_client = failure == "custom_reader"
    registry = ClientRegistry() if use_client else None
    config = SheetConfig(
        auto_detect=not use_client, header_detection_mode="auto", header_fallback="error"
    )
    expected_error = FormatError if use_client else StructureError
    with MessyWorkbook(path, sheet_config=config, registry=registry) as book:
        with pytest.raises(expected_error) as direct:
            book.to_dataframe(sheet="Problem")
        frames, errors = book.to_dataframes(include_errors=True)
        successful = book.to_dataframes()
    assert list(frames) == list(successful) == ["Before", "After"]
    assert len(errors) == 1 and isinstance(errors[0], SheetError)
    error = json.loads(json.dumps(errors[0].to_dict()))
    assert error["sheet_name"] == "Problem"
    assert error["error_type"] == expected_error.__name__
    assert error["message"] == str(direct.value)
    assert error["context"] == direct.value.context
    if use_client:
        assert error["context"]["sheet"] == "Problem"
    for name, values in [("Before", [0, 1]), ("After", [2, 3])]:
        assert frames[name].values.tolist() == [values]
        pd.testing.assert_frame_equal(frames[name], successful[name])
