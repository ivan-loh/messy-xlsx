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


@pytest.mark.parametrize("strategy", list(MergeStrategy))
def test_merge_strategies_differentiate_stale_non_anchor_xml_values(tmp_path, strategy):
    """SKIP preserves stale non-anchor XML values, FIRST_ONLY clears them, FILL overwrites with anchor."""
    import xml.etree.ElementTree as ET
    from zipfile import ZipFile

    path = tmp_path / "stale_merged.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Region", "Category", "Units"])
    ws.append(["East", "STALE_B2", 10])
    ws.append(["STALE_A3", "STALE_B3", 20])
    wb.save(path)
    wb.close()

    # Inject <mergeCells><mergeCell ref="A2:B3"/></mergeCells> directly so stale covered cell values survive in XML
    patched = tmp_path / "stale_merged_patched.xlsx"
    with ZipFile(path, "r") as zin, ZipFile(patched, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                text = data.decode("utf-8")
                merge_xml = '<mergeCells count="1"><mergeCell ref="A2:B3"/></mergeCells>'
                text = text.replace("</worksheet>", f"{merge_xml}</worksheet>")
                # Confirm XML stays well-formed
                ET.fromstring(text.encode("utf-8"))
                data = text.encode("utf-8")
            zout.writestr(info, data)
    patched.replace(path)

    # Use evaluate_formulas=False to exercise openpyxl merge path directly with stale non-anchor cells
    config = SheetConfig(
        merge_strategy=strategy,
        auto_detect=False,
        normalize=False,
        evaluate_formulas=False,
    )
    with MessyWorkbook(path, sheet_config=config) as book:
        frame = book.to_dataframe()

    area = frame.iloc[:2, :2]
    if strategy == MergeStrategy.FILL:
        assert area.values.tolist() == [["East", "East"], ["East", "East"]]
    elif strategy == MergeStrategy.FIRST_ONLY:
        assert area.iat[0, 0] == "East"
        assert pd.isna(area).values.tolist() == [[False, True], [True, True]]
    else:
        assert strategy == MergeStrategy.SKIP
        assert area.values.tolist() == [["East", "STALE_B2"], ["STALE_A3", "STALE_B3"]]


def test_multi_row_merged_headers_with_manual_mode(tmp_path):
    """Multi-row merged parent headers combine cleanly under manual header_rows=2."""
    path = tmp_path / "multi_row_merged_headers.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Q1"
    ws["C1"] = "Q2"
    ws.merge_cells("A1:B1")
    ws.merge_cells("C1:D1")
    ws.append(["Rev", "Cost", "Rev", "Cost"])
    ws.append([100, 40, 150, 60])
    wb.save(path)
    wb.close()

    with MessyWorkbook(
        path,
        sheet_config=SheetConfig(
            header_rows=2,
            header_detection_mode="manual",
            merge_strategy="fill",
            sanitize_column_names=False,
        ),
    ) as book:
        df = book.to_dataframe()

    assert list(df.columns) == ["Q1__Rev", "Q1__Cost", "Q2__Rev", "Q2__Cost"]
    assert df.values.tolist() == [[100, 40, 150, 60]]
