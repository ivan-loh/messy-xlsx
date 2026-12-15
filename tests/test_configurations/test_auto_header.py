"""Public outcomes when a table moves inside a worksheet."""

from io import BytesIO

import openpyxl
import pytest
from hypothesis import given, settings
from hypothesis import strategies as st

from messy_xlsx import MessyWorkbook, SheetConfig

pytestmark = pytest.mark.contract


@settings(max_examples=12, deadline=None, derandomize=True)
@given(
    width=st.integers(2, 9),
    banners=st.integers(0, 5),
    gap=st.booleans(),
    values=st.lists(st.integers(-5000, 5000), min_size=1, max_size=8),
)
def test_generated_headers_and_records_survive_shifting(width, banners, gap, values):
    labels = [f"field_{col}" for col in range(width)]
    records = [tuple(value + col for col in range(width)) for value in values]
    stream = BytesIO()
    book = openpyxl.Workbook()
    sheet = book.active
    for n in range(banners):
        sheet.append([f"Inventory {n}"])
    if gap:
        sheet.append([])
    sheet.append(labels)
    for record in records:
        sheet.append(record)
    book.save(stream)
    book.close()

    for config in (
        SheetConfig(),
        SheetConfig(header_detection_mode="auto", header_fallback="error"),
    ):
        with MessyWorkbook(stream, sheet_config=config) as workbook:
            structure = workbook.get_structure()
            frame = workbook.to_dataframe()
        assert structure.header_row == banners + int(gap) + 1
        assert structure.metadata_rows == list(range(1, banners + 1))
        assert structure.suggested_skip_rows == banners + int(gap)
        assert list(frame.columns) == labels
        assert list(frame.itertuples(index=False, name=None)) == records


@pytest.mark.parametrize("hidden", [False, True])
@pytest.mark.parametrize("include_hidden", [False, True])
def test_headers_use_physical_coordinates_before_visibility_filters(
    tmp_path, hidden, include_hidden
):
    path = tmp_path / "visibility.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Inventory"])
    sheet.append(["Department", "Quantity"])
    sheet.append(["Sourcing", -10])
    sheet.append(["Logistics", 0])
    sheet.append(["Production", 33])
    sheet.row_dimensions[1].hidden = hidden
    sheet.row_dimensions[4].hidden = hidden
    book.save(path)
    book.close()

    config = SheetConfig(include_hidden=include_hidden)
    with MessyWorkbook(path, sheet_config=config) as workbook:
        assert workbook.get_structure().header_row == 2
        result = workbook.to_dataframe()
    expected = [("Sourcing", -10), ("Logistics", 0), ("Production", 33)]
    if hidden and not include_hidden:
        del expected[1]
    assert list(result.columns) == ["department", "quantity"]
    assert list(result.itertuples(index=False, name=None)) == expected
