"""Direct reads must not use records as replacement labels."""

from io import BytesIO

import openpyxl
import pytest
from hypothesis import example, given, settings
from hypothesis import strategies as st

from messy_xlsx import MessyWorkbook, SheetConfig, StructureError, read_excel, read_excel_tables

pytestmark = pytest.mark.contract


def _source(rows, *, top=0, left=0, hidden=()):
    book = openpyxl.Workbook()
    for row_index, row in enumerate(rows, top + 1):
        for col_index, value in enumerate(row, left + 1):
            book.active.cell(row_index, col_index, value)
    for row_index in hidden:
        book.active.row_dimensions[row_index + top].hidden = True
    source = BytesIO()
    book.save(source)
    book.close()
    source.seek(4)
    return source


@settings(max_examples=16, deadline=None)
@given(
    label=st.sampled_from(["Label", "Category code", "Référence", "分類"]),
    names=st.lists(
        st.text(alphabet="abcdef", min_size=1, max_size=10),
        min_size=2,
        max_size=9,
    ),
    top=st.integers(0, 25),
    left=st.integers(0, 5),
)
@example(label="Label", names=["Desk", "Lamp", "Chair"], top=0, left=0)
def test_later_identifier_is_data_independent_of_value_order(label, names, top, left):
    values = [names[0], "Product_ID", *names[1:]]
    for records in (values, values[::-1]):
        source = _source([[v] for v in [label, *records]], top=top, left=left)
        config = SheetConfig(sanitize_column_names=False)
        with MessyWorkbook(source, sheet_config=config) as workbook:
            sheet = workbook.get_sheet()
            assert sheet.structure.header_row == top + 1
            for frame in (sheet.to_dataframe(), sheet.tables[0].to_dataframe()):
                assert frame.to_dict("list") == {label: records}
        assert source.tell() == 4


@pytest.mark.parametrize("top", [0, 1, 13])
@pytest.mark.parametrize("values", [[0, 2, -32], [17, "Product_ID", 23], [12.75]])
def test_numeric_first_list_keeps_all_records(top, values):
    source = _source([[value] for value in values], top=top)
    with MessyWorkbook(source) as workbook:
        assert workbook.get_structure().header_row is None
        sheet = workbook.get_sheet()
        for frame in (sheet.to_dataframe(), sheet.tables[0].to_dataframe()):
            assert list(frame.columns) == ["col_0"]
            expected = list(map(str, values)) if any(isinstance(v, str) for v in values) else values
            assert frame.iloc[:, 0].tolist() == expected
        raw = sheet.to_dataframe(SheetConfig(normalize=False))
        assert raw.iloc[:, 0].tolist() == values


def test_numeric_list_explicit_fallback_policies_and_manual_headers():
    source = _source([[125], [250], [375]])
    assert read_excel(source, header_detection_mode="manual").iloc[:, 0].tolist() == [250, 375]
    assert read_excel(source, header_detection_mode="auto", header_fallback="first_row").iloc[
        :, 0
    ].tolist() == [250, 375]
    with pytest.raises(StructureError):
        read_excel(source, header_detection_mode="auto", header_fallback="error")


def test_single_column_respects_a_matching_pattern_and_ignores_unrelated_patterns():
    source = _source([["Banner"], ["Order region"], ["North"], ["Cost_ID"], ["West"]], top=2)
    assert read_excel(source, header_patterns=["absent"]).to_dict("list") == {
        "banner": ["Order region", "North", "Cost_ID", "West"]
    }
    assert read_excel(source, header_patterns=[r"^order\s+region$"]).to_dict("list") == {
        "order_region": ["North", "Cost_ID", "West"]
    }


@pytest.mark.parametrize("top", [0, 3])
@pytest.mark.parametrize("mode", ["smart", "auto"])
@pytest.mark.parametrize("formulas", [False, True])
def test_hidden_labels_cannot_consume_the_first_visible_record(top, mode, formulas):
    rows = [["Report"], ["Secret key", "Secret price"], ["A", 1], ["Hidden", -1], ["B", 2]]
    source = _source(rows, top=top, hidden=[2, 4])
    config = SheetConfig(header_detection_mode=mode, evaluate_formulas=formulas)
    with MessyWorkbook(source, sheet_config=config) as workbook:
        sheet = workbook.get_sheet()
        assert sheet.structure.header_row == top + 2
        for frame in (sheet.to_dataframe(), sheet.tables[0].to_dataframe()):
            assert frame.to_dict("list") == {"col_0": ["A", "B"], "col_1": [1, 2]}


def test_visibility_and_manual_override_change_the_selected_header():
    source = _source([["Private", "Cost"], ["Name", 1], ["B", 2]], hidden=[1])
    assert read_excel(source, include_hidden=True).to_dict("list") == {
        "private": ["Name", "B"],
        "cost": [1, 2],
    }
    assert read_excel(source, header_detection_mode="manual").to_dict("list") == {
        "name": ["B"],
        "col_1": [2],
    }
    assert read_excel(source, auto_detect=False, header_rows=0).values.tolist() == [
        ["Name", 1],
        ["B", 2],
    ]


@pytest.mark.parametrize("first_hidden", [True, False])
def test_empty_fragment_recovery_rechecks_visibility_of_each_table_header(first_hidden):
    source = _source(
        [
            ["Overview"],
            [],
            [],
            ["Region", "Qty"],
            ["A", 1],
            ["B", 2],
            [],
            [],
            ["Other", "Id"],
            ["Z", 8],
        ],
        hidden=[1] if first_hidden else [4],
    )
    expected = (
        {"region": ["A", "B"], "qty": [1, 2]}
        if first_hidden
        else {
            "col_0": ["A", "B"],
            "col_1": [1, 2],
        }
    )
    assert read_excel(source).to_dict("list") == expected
    assert read_excel_tables(source)[1].to_dict("list") == expected


def test_low_confidence_hidden_heading_keeps_visible_text_rows():
    rows = [["Private heading", "Internal label"], ["book A", "box B"], ["book C", "box D"]]
    source = _source(rows, hidden=[1])
    with MessyWorkbook(source) as workbook:
        assert workbook.get_structure().header_row == 1
        sheet = workbook.get_sheet()
        for frame in (sheet.to_dataframe(), sheet.tables[0].to_dataframe()):
            assert frame.values.tolist() == rows[1:]


def test_hidden_banner_does_not_disable_a_visible_heading_or_a_separate_range():
    source = _source(
        [["Internal heading"], ["Region", "Qty"], ["A", 1], ["B", 2]],
        hidden=[1],
    )
    assert read_excel(source).to_dict("list") == {"region": ["A", "B"], "qty": [1, 2]}
    selection = read_excel(source, cell_range="A2:B4")
    assert selection.to_dict("list") == {"region": ["A", "B"], "qty": [1, 2]}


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


def test_hidden_columns_excluded_without_shifting_visible_headers(tmp_path):
    """Hidden columns are excluded by default while preserving visible headers and data alignment."""
    path = tmp_path / "hidden_cols.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Region", "InternalNote", "Revenue"])
    ws.append(["North", "secret-1", 100])
    ws.append(["South", "secret-2", 250])
    ws.column_dimensions["B"].hidden = True
    wb.save(path)
    wb.close()

    assert read_excel(path).to_dict("list") == {"region": ["North", "South"], "revenue": [100, 250]}
    assert read_excel(path, include_hidden=True).to_dict("list") == {
        "region": ["North", "South"],
        "internal_note": ["secret-1", "secret-2"],
        "revenue": [100, 250],
    }
