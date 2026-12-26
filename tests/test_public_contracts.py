"""Consumer contracts exercised without depending on a particular reader."""

from copy import deepcopy
from datetime import datetime
from importlib import import_module
from io import BytesIO
from string import ascii_lowercase

import openpyxl
import pandas as pd
import pytest
from hypothesis import example, given, settings
from hypothesis import strategies as st
from openpyxl.utils import get_column_letter, quote_sheetname

import messy_xlsx as api

pytestmark = pytest.mark.contract


def _save(book):
    stream = BytesIO()
    book.save(stream)
    book.close()
    stream.seek(3)
    return stream


@settings(max_examples=18, deadline=None)
@given(
    sheet_name=st.text(alphabet=ascii_lowercase + " !'ü界", min_size=1, max_size=16).filter(
        lambda name: bool(name.strip())
    ),
    row=st.integers(1, 100),
    col=st.integers(1, 750),
    value=st.integers(-(10**9), 10**9),
)
@example(sheet_name="a'", row=1, col=1, value=0)
@example(sheet_name="D'Angelo! Q1", row=4, col=26, value=-10)
def test_quoted_absolute_references_select_the_right_sheet_and_coordinate(
    sheet_name, row, col, value
):
    source = openpyxl.Workbook()
    source.active.title = "0"
    source.active.cell(row, col, value + 1)
    target = source.create_sheet(sheet_name)
    target.cell(row, col, value)
    target.cell(row + 1, col + 1, value - 1)
    stream = _save(source)
    address = f"${get_column_letter(col)}${row}"
    with api.MessyWorkbook(stream) as book:
        sheet = book.get_sheet(name=sheet_name)
        expected = sheet.get_cell(row=row, col=col)
        assert expected.value == value
        assert expected.data_type == api.DataType.NUMBER
        assert book.get_cell_by_ref(ref=f"{quote_sheetname(sheet_name)}!{address}") == expected
        assert book.get_cell_by_ref(address).value == value + 1
        assert sheet[address] == expected
        window = sheet[f"{address}:{get_column_letter(col + 1)}{row + 1}"]
        assert [[cell.value for cell in line] for line in window] == [
            [value, None],
            [None, value - 1],
        ]
        assert list(sheet.iter_rows(row, row + 1, col, col + 1)) == window
    assert not stream.closed and stream.tell() == 3


@pytest.mark.parametrize(
    "code", ["#N/A", "#NAME?", "#DIV/0!", "#NUM!", "#REF!", "#NULL!", "#VALUE!"]
)
def test_excel_errors_are_distinct_from_ordinary_text(code):
    source = openpyxl.Workbook()
    source.active.append([code, "#Important!", 0, False, datetime(2025, 4, 5)])
    source.active.append([code, "literal"])
    source.active["A2"].data_type = "s"
    with api.MessyWorkbook(_save(source)) as book:
        cells = book.get_sheet()["A1:F1"][0]
        literal = book.get_cell_by_ref("A2")
        assert literal.value == code and literal.data_type == "text" and not literal.is_error
        for include_hidden in (False, True):
            raw = book.to_dataframe(
                config=api.SheetConfig(
                    auto_detect=False, header_rows=0, normalize=False, include_hidden=include_hidden
                )
            )
            assert pd.isna(raw.iat[0, 0])
            assert raw.iat[1, 0] == code
    assert [cell.value for cell in cells] == [
        code,
        "#Important!",
        0,
        False,
        datetime(2025, 4, 5),
        None,
    ]
    assert [cell.is_error for cell in cells] == [True, False, False, False, False, False]
    assert [cell.data_type for cell in cells] == [
        "error",
        "text",
        "number",
        "boolean",
        "date",
        "empty",
    ]


def test_cell_visibility_agrees_with_dataframe_for_grouped_columns():
    source = openpyxl.Workbook()
    sheet = source.active
    sheet.append(["One", "Two", "Three", "Four", "Five"])
    sheet.append([10, 20, 30, 40, 50])
    sheet.append([11, 21, 31, 41, 51])
    sheet.column_dimensions.group("B", "D", hidden=True)
    sheet.row_dimensions[3].hidden = True
    with api.MessyWorkbook(_save(source)) as book:
        rows = book.get_sheet()["A2:E3"]
        assert [cell.is_hidden for cell in rows[0]] == [False, True, True, True, False]
        assert all(cell.is_hidden for cell in rows[1])
        assert book.to_dataframe().to_dict("list") == {"one": [10], "five": [50]}
        visible = book.to_dataframe(config=api.SheetConfig(include_hidden=True))
        assert visible.values.tolist() == [[cell.value for cell in row] for row in rows]


@pytest.mark.parametrize("offset, gap, titles", [(0, 2, (1, 1)), (3, 4, (0, 1)), (1, 3, (1, 0))])
def test_independent_table_headers_and_rows(tmp_path, offset, gap, titles):
    path = tmp_path / "sections.xlsx"
    source = openpyxl.Workbook()
    sheet = source.active
    sheet.title = "Details"
    for _ in range(offset):
        sheet.append([])
    expected = []
    for section, (label, count) in enumerate(zip(["Price", "Quantity"], [3, 5], strict=True)):
        if section:
            for _ in range(gap):
                sheet.append([])
        if titles[section]:
            sheet.append([f"Section {section}"])
        sheet.append(["Product", label])
        rows = [[f"Item {i}", i + section * 100] for i in range(count)]
        for values in rows:
            sheet.append(values)
        expected.append(pd.DataFrame(rows, columns=["product", label.lower()]))
    source.save(path)
    source.close()
    config = api.SheetConfig()
    before = deepcopy(config)
    with api.MessyWorkbook(path) as book:
        target = book.get_sheet("Details")
        assert target.has_multiple_tables
        tables = target.tables
        assert [table.row_count for table in tables] == [len(frame) for frame in expected]
        assert [table.column_count for table in tables] == [2, 2]
        by_table = [table.to_dataframe(config) for table in tables]
    quick = api.read_excel_tables(file_path=str(path), sheet="Details")
    for want, actual, via_helper in zip(expected, by_table, quick, strict=True):
        pd.testing.assert_frame_equal(actual, want)
        pd.testing.assert_frame_equal(via_helper, want)
    assert config == before


def test_table_header_detection_respects_manual_overrides(messy_xlsx):
    with api.MessyWorkbook(messy_xlsx) as book:
        table = book.get_sheet().tables[0]
        detected = table.to_dataframe()
        explicit = table.to_dataframe(
            api.SheetConfig(header_detection_mode="manual", header_rows=0, normalize=False)
        )
        assert detected["product"].tolist() == ["Widget A", "Widget B", "Grand Total"]
        assert explicit.iat[0, 0] == "Monthly Sales Report"
        assert explicit.iat[3, 0] == "Product"
        assert explicit.iat[4, 0] == "Widget A"


@pytest.mark.parametrize("filtered_by", ["pivot", "size"])
def test_explicit_sheet_read_retains_header_even_when_excluded_from_bulk(tmp_path, filtered_by):
    path = tmp_path / "filtered.xlsx"
    source = openpyxl.Workbook()
    sheet = source.active
    sheet.title = "Report"
    sheet.append(["Generated by Operations"])
    sheet.append(["Row Labels" if filtered_by == "pivot" else "Region", "Amount"])
    sheet.append(["North", 1])
    sheet.append(["South", 2])
    source.save(path)
    source.close()

    options = api.MultiSheetOptions(min_rows=5 if filtered_by == "size" else 2)
    reader = api.MultiSheetParser(file_path=path, options=options)
    (info,) = reader.analyze_sheets()
    assert info.skip_reason
    assert reader.parse_all() == {}
    assert info.header_row == 1
    expected_key = "row_labels" if filtered_by == "pivot" else "region"
    assert reader.parse_sheet(sheet_name="Report").to_dict("list") == {
        expected_key: ["North", "South"],
        "amount": [1, 2],
    }


@pytest.mark.parametrize("auto_detect", [True, False])
def test_manual_skip_is_relative_to_each_table(multi_table_xlsx, auto_detect):
    config = api.SheetConfig(
        auto_detect=auto_detect, header_detection_mode="manual", skip_rows=1, header_rows=1
    )
    with api.MessyWorkbook(multi_table_xlsx) as book:
        sales, stock = book.get_sheet().tables
        assert sales.to_dataframe(config).to_dict("list") == {
            "product": ["A", "B"],
            "amount": [100, 200],
        }
        assert stock.to_dataframe(config).to_dict("list") == {
            "product": ["A", "B"],
            "stock": [50, 75],
        }
        config.skip_rows = stock.end_row - stock.start_row + 1
        with pytest.raises(api.StructureError):
            stock.to_dataframe(config)
    assert config.cell_range is None


def test_legacy_positional_multi_sheet_options_still_route_to_the_right_fields(sample_xlsx):
    """The arguments through sheet_filter were positional in 0.9 and 0.10."""
    selected = []

    def choose(info):
        selected.append((info.name, info.row_count, info.col_count, info.header_row))
        return True

    options = api.MultiSheetOptions(
        ["Data"], False, True, 3, 2, 8, False, True, False, True, False, ",", ".", choose
    )
    expected = {
        "sheets": ["Data"],
        "skip_pivots": False,
        "skip_empty": True,
        "min_rows": 3,
        "min_cols": 2,
        "header_scan_rows": 8,
        "clean_column_names": False,
        "ensure_type_consistency": True,
        "use_extended_missing_list": False,
        "preserve_types": True,
        "normalize_numbers": False,
        "decimal_separator": ",",
        "thousands_separator": ".",
        "sheet_filter": choose,
    }
    assert options == api.MultiSheetOptions(**expected)
    legacy = api.MultiSheetParser(str(sample_xlsx), options).parse_all()
    modern = api.read_all_sheets(file_path=sample_xlsx, **expected)
    assert selected == [("Data", 4, 3, 0)] * 2
    assert list(legacy) == list(modern) == ["Data"]
    assert legacy["Data"].columns.tolist() == ["Name", "Age", "City"]
    assert legacy["Data"]["Age"].tolist() == [30, 25, 35]
    pd.testing.assert_frame_equal(legacy["Data"], modern["Data"])


@pytest.mark.parametrize(
    "module, name",
    [
        ("models", "CellValue"),
        ("models", "SheetConfig"),
        ("exceptions", "FileError"),
        ("exceptions", "CircularReferenceError"),
        ("formulas", "FormulaConfig"),
        ("multi_sheet", "MultiSheetParser"),
        ("workbook", "MessyWorkbook"),
    ],
)
def test_submodule_imports_refer_to_same_public_types(module, name):
    """Top-level exports and submodule definitions must be identical objects."""
    assert getattr(import_module(f"messy_xlsx.{module}"), name) is getattr(api, name)


def test_public_exception_hierarchy():
    """All library exception classes derive cleanly from MessyXlsxError."""
    for exc_cls in (
        api.FileError,
        api.FormatError,
        api.StructureError,
        api.NormalizationError,
        api.FormulaError,
        api.CircularReferenceError,
        api.UnsupportedFunctionError,
    ):
        assert issubclass(exc_cls, api.MessyXlsxError)
    assert issubclass(api.CircularReferenceError, api.FormulaError)
    assert issubclass(api.UnsupportedFunctionError, api.FormulaError)


def test_read_all_sheets_matches_workbook_to_dataframes_for_data_sheets(tmp_path):
    """read_all_sheets() and MessyWorkbook.to_dataframes() produce identical data on normal sheets."""
    path = tmp_path / "two_sheets.xlsx"
    source = openpyxl.Workbook()
    first = source.active
    first.title = "First"
    first.append(["Name", "Value"])
    first.append(["A", 1])
    second = source.create_sheet("Second")
    second.append(["Name", "Value"])
    second.append(["B", 2])
    source.save(path)
    source.close()

    helper_results = api.read_all_sheets(path)
    with api.MessyWorkbook(path) as workbook:
        workbook_results = workbook.to_dataframes()

    assert list(helper_results) == list(workbook_results) == ["First", "Second"]
    for name in helper_results:
        pd.testing.assert_frame_equal(helper_results[name], workbook_results[name])


def test_get_structure_respects_workbook_header_patterns_without_cache_leak(tmp_path):
    """Detection configuration (header_patterns) must not leak through the global structure cache."""
    path = tmp_path / "pattern_cache.xlsx"
    source = openpyxl.Workbook()
    sheet = source.active
    sheet.append(["First field", "Second field", "Third field"])
    sheet.append([1, 2, 3])
    source.save(path)
    source.close()

    plain_config = api.SheetConfig(header_patterns=None)
    pattern_config = api.SheetConfig(
        header_patterns=[r"first field", r"second field", r"third field"]
    )

    with api.MessyWorkbook(path, sheet_config=plain_config) as workbook:
        plain = workbook.get_structure()
    with api.MessyWorkbook(path, sheet_config=pattern_config) as workbook:
        patterned = workbook.get_structure()

    assert patterned.header_confidence > plain.header_confidence
