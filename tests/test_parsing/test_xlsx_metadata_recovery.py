"""Unrecognized view and sorting metadata must not discard worksheet values."""

from datetime import datetime
from io import BytesIO
from zipfile import ZipFile

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.parsing import ParseOptions, XLSXHandler
from messy_xlsx.parsing.parse_plan import compile_parse_plan

pytestmark = pytest.mark.contract


@pytest.fixture(params=["view", "sort"])
def workbook_with_bad_metadata(request):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Orders"
    sheet.append(["Area", "Zone", "Code", "Submitted", "Units", "Double", "Sent"])
    for idx in range(2, 6):
        sheet.append(
            [
                "South" if idx < 5 else "East",
                None,
                f"{idx:04d}",
                datetime(2025, 6, idx),
                idx * 9,
                f"=E{idx}*2",
                idx % 2 == 0,
            ]
        )
    sheet.merge_cells("A2:B4")
    sheet.row_dimensions[2].hidden = True
    sheet.column_dimensions.group("B", "C", hidden=True)
    sheet.auto_filter.ref = "A1:G5"
    sheet.auto_filter.add_sort_condition("E2:E5")
    source = BytesIO()
    book.save(source)
    book.close()

    # Only the unsupported display setting or invalid sort reference changes.
    if request.param == "view":
        before, after = b"<sheetViews>", b'<sheetViews showGridLines="0">'
    else:
        before, after = b'<sortState ref="A1:G5"', b'<sortState ref="#REF!"'
    modified = BytesIO()
    with ZipFile(source) as original, ZipFile(modified, "w") as target:
        for entry in original.infolist():
            content = original.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                assert content.count(before) == 1
                content = content.replace(before, after)
            target.writestr(entry, content)
    modified.seek(11)
    return modified


def test_incompatible_metadata_keeps_visible_data_and_formulas(workbook_with_bad_metadata):
    source = workbook_with_bad_metadata
    with MessyWorkbook(source) as workbook:
        actual = workbook.to_dataframe(
            "Orders", config=SheetConfig(evaluate_formulas=False, normalize=False)
        )
    expected = pd.DataFrame(
        {
            "area": ["South", "South", "East"],
            "submitted": [datetime(2025, 6, i) for i in (3, 4, 5)],
            "units": [27, 36, 45],
            "double": ["=E3*2", "=E4*2", "=E5*2"],
            "sent": [False, True, False],
        }
    )
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)
    assert source.tell() == 11 and not source.closed


@pytest.mark.parametrize("strategy", ["fill", "first_only", "skip"])
def test_range_keeps_offscreen_merge_anchor_and_text_ids(workbook_with_bad_metadata, strategy):
    source = workbook_with_bad_metadata
    options = ParseOptions(header_rows=0, cell_range="B3:E5", merge_strategy=strategy)
    actual = XLSXHandler().parse(source, "Orders", options)
    label = "South" if strategy == "fill" else None
    expected = pd.DataFrame(
        {
            "col_0": [label, label, None],
            "col_1": ["0003", "0004", "0005"],
            "col_2": [datetime(2025, 6, i) for i in (3, 4, 5)],
            "col_3": [27, 36, 45],
        }
    )
    pd.testing.assert_frame_equal(actual, expected, check_exact=True)
    assert source.tell() == 11 and not source.closed


def test_incompatible_metadata_respects_hidden_rows_and_groups(workbook_with_bad_metadata):
    source = workbook_with_bad_metadata
    frame = XLSXHandler().parse(
        source, "Orders", ParseOptions(ignore_hidden=True, cell_range="A1:G5")
    )
    assert frame.columns.tolist() == ["Area", "Submitted", "Units", "Double", "Sent"]
    assert frame["Area"].tolist() == ["South", "South", "East"]
    assert frame["Units"].tolist() == [27, 36, 45]
    assert frame["Double"].isna().all()
    assert source.tell() == 11 and not source.closed


def test_native_read_uses_hidden_coordinates_despite_incompatible_metadata(
    workbook_with_bad_metadata, monkeypatch
):
    source = workbook_with_bad_metadata

    def unexpected_load(*args, **kwargs):
        pytest.fail("A cached read with known visibility should reuse the native sheet")

    monkeypatch.setattr("messy_xlsx.parsing.xlsx_handler.load_workbook", unexpected_load)
    with MessyWorkbook(source) as workbook:
        frame = workbook.to_dataframe("Orders", config=SheetConfig(normalize=False))
        complete = workbook.to_dataframe(
            "Orders", config=SheetConfig(normalize=False, include_hidden=True)
        )
    assert frame.columns.tolist() == ["area", "submitted", "units", "double", "sent"]
    assert frame["area"].tolist() == ["South", "South", "East"]
    assert frame["units"].tolist() == [27, 36, 45]
    assert frame["sent"].tolist() == [False, True, False]
    assert frame["double"].isna().all()
    assert complete["code"].tolist() == ["0002", "0003", "0004", "0005"]
    assert complete["units"].tolist() == [18, 27, 36, 45]
    assert source.tell() == 11 and not source.closed


def test_bounded_read_uses_snapshot_and_counts_only_visible_rows(workbook_with_bad_metadata):
    source = workbook_with_bad_metadata
    with MessyWorkbook(source) as workbook:
        structure = workbook.get_structure("Orders")
    plan = compile_parse_plan(SheetConfig(), structure, "xlsx")
    structure.hidden_rows.clear()
    structure.hidden_columns.clear()
    options = plan.to_parse_options()
    options.max_rows = 1
    options.na_values = ["Area", "South"]
    frame = XLSXHandler().parse(source, "Orders", options)
    assert frame.columns.tolist() == ["Area", "Submitted", "Units", "Double", "Sent"]
    assert frame["Units"].tolist() == [27]
    assert frame["Area"].isna().tolist() == [True]
    assert frame["Submitted"].tolist() == [datetime(2025, 6, 3)]


@pytest.mark.parametrize("strategy", ["fill", "first_only", "skip"])
def test_cached_and_streamed_visibility_agree_before_header_and_footer(
    tmp_path, set_formula_cache, strategy
):
    path = tmp_path / "hidden.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Hidden title"])
    sheet.append(["Banner"])
    sheet.append(["Group", "Internal", "Code", "Units", "Cached"])
    sheet.append(["North", 999, "0004", 333, "=D4*2"])
    sheet.append([None, 1, "0005", 10, "=D5*2"])
    sheet.append([None, 2, "0006", 15, "=D6*2"])
    sheet.append(["East", 3, "0007", 25, "=D7*2"])
    sheet.append(["Footer"])
    sheet.append(["Hidden footer"])
    sheet.merge_cells("A4:A6")
    for row in (1, 4, 9):
        sheet.row_dimensions[row].hidden = True
    sheet.column_dimensions["B"].hidden = True
    book.save(path)
    book.close()
    set_formula_cache(path, "E5", "D5*2", 20)
    set_formula_cache(path, "E6", "D6*2", 0)
    options = {
        "normalize": False,
        "sanitize_column_names": False,
        "skip_rows": 1,
        "skip_footer": 1,
        "header_detection_mode": "manual",
        "merge_strategy": strategy,
    }
    label = "North" if strategy == "fill" else None
    expected = pd.DataFrame(
        {
            "Group": [label, label, "East"],
            "Code": ["0005", "0006", "0007"],
            "Units": [10, 15, 25],
            "Cached": [20, 0, None],
        }
    )
    with MessyWorkbook(path) as workbook:
        for detect in (True, False):
            result = workbook.to_dataframe(config=SheetConfig(auto_detect=detect, **options))
            pd.testing.assert_frame_equal(result, expected, check_exact=True)
