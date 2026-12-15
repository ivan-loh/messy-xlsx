"""Merged regions keep the anchor and never change unrelated cells."""

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MergeStrategy, MessyWorkbook, SheetConfig

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("strategy", list(MergeStrategy))
@pytest.mark.parametrize("auto_detect", [True, False])
def test_merge_strategies(tmp_path, strategy, auto_detect):
    path = tmp_path / "merged.xlsx"
    source = openpyxl.Workbook()
    sheet = source.active
    sheet.append(["Region", "Category", "Units", "Price"])
    sheet.append(["East", "Parts", 10, 1])
    sheet.append([None, None, 20, 2])
    sheet.append(["West", "Tools", 30, 3])
    sheet.merge_cells("A2:B3")
    source.save(path)
    source.close()

    config = SheetConfig(merge_strategy=strategy, auto_detect=auto_detect, normalize=False)
    with MessyWorkbook(path, sheet_config=config) as book:
        frame = book.to_dataframe()
        assert book.get_sheet()["B3"].is_merged
        assert not book.get_sheet()["C3"].is_merged
    assert frame.columns.tolist() == ["region", "category", "units", "price"]
    assert frame[["units", "price"]].values.tolist() == [[10, 1], [20, 2], [30, 3]]
    assert frame.iloc[2].tolist() == ["West", "Tools", 30, 3]
    area = frame.iloc[:2, :2]
    if strategy == MergeStrategy.FILL:
        assert area.values.tolist() == [["East", "East"], ["East", "East"]]
    else:
        assert area.iat[0, 0] == "East"
        assert pd.isna(area).values.tolist() == [[False, True], [True, True]]


@pytest.mark.parametrize("strategy", ["fill", "skip", "first_only"])
def test_merged_banner_is_excluded_from_detected_header(merged_cells_xlsx, strategy):
    config = SheetConfig(merge_strategy=strategy)
    with MessyWorkbook(merged_cells_xlsx, sheet_config=config) as book:
        info = book.get_structure()
        assert info.header_row == 2
        assert info.merged_ranges == [(1, 1, 1, 3)]
        expected = pd.DataFrame({"region": ["North", "South"], "q1": [100, 200], "q2": [150, 250]})
        pd.testing.assert_frame_equal(book.to_dataframe(), expected)
        pd.testing.assert_frame_equal(book.get_sheet().tables[0].to_dataframe(), expected)
