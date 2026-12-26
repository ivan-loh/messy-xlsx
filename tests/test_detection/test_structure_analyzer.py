"""Unit and contract tests for StructureAnalyzer."""

from __future__ import annotations

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook
from messy_xlsx.cache import StructureCache
from messy_xlsx.detection import StructureAnalyzer

pytestmark = pytest.mark.contract


class TestStructureAnalyzer:
    """Test structure analysis across clean, messy, merged, pivot, footer, and multi-table sheets."""

    def test_analyze_simple_structure(self, sample_xlsx):
        with MessyWorkbook(sample_xlsx) as wb:
            structure = wb.get_structure("Data")

            assert structure.num_tables == 1
            assert structure.detected_locale == "en_US"
            assert not structure.is_empty
            assert not structure.is_pivot
            assert not structure.has_formulas
            assert structure.blank_rows == []
            assert structure.metadata_rows == []
            assert structure.header_row == 1
            assert 0.5 <= structure.header_confidence <= 1
            assert (structure.data_start_row, structure.data_end_row) == (1, 4)
            assert (structure.data_start_col, structure.data_end_col) == (1, 3)

    def test_detect_messy_structure_and_formulas(self, messy_xlsx):
        with MessyWorkbook(messy_xlsx) as wb:
            structure = wb.get_structure("Report")

            assert structure.header_row == 4
            assert structure.metadata_rows == [1, 2]
            assert structure.blank_rows == [3, 7]
            assert not structure.is_pivot
            assert structure.has_formulas is True
            # Grand Total row must not be stripped as an inferred notes footer
            assert structure.suggested_skip_footer == 0

    def test_detect_pivot_merged_headers_merged_data_and_notes_footer(self, tmp_path):
        """Positive detection checks for is_pivot, merged_in_headers, merged_in_data, and skip_footer."""
        path = tmp_path / "features.xlsx"
        wb = openpyxl.Workbook()

        # Sheet 1: Pivot-like sheet
        ws_pivot = wb.active
        ws_pivot.title = "Pivot"
        ws_pivot.append(["Row Labels", "Sum of Revenue"])
        ws_pivot.append(["North", 1000])
        ws_pivot.append(["Grand Total", 1000])

        # Sheet 2: Merged headers + merged data + trailing notes footer
        ws_merged = wb.create_sheet("MergedAndFooter")
        ws_merged.append(["Region", "Sales", "Notes"])
        ws_merged.merge_cells("A1:B1")  # Merged inside header row
        ws_merged.append(["North", 100, "ok"])
        ws_merged.append(["North", 200, "ok"])
        ws_merged.merge_cells("A2:A3")  # Merged inside data rows
        ws_merged.append(["South", 300, "ok"])
        ws_merged.append([])
        ws_merged.append(["Source: Internal Finance Export"])
        ws_merged.append(["Notes: Preliminary unaudited figures"])

        wb.save(path)
        wb.close()

        analyzer = StructureAnalyzer()
        pivot_info = analyzer.analyze(path, "Pivot")
        assert pivot_info.is_pivot is True

        merged_info = analyzer.analyze(path, "MergedAndFooter")
        assert merged_info.header_row == 1
        assert merged_info.merged_in_headers is True
        assert merged_info.merged_in_data is True
        assert merged_info.suggested_skip_footer >= 2

    def test_uncached_formula_outside_data_does_not_expand_structure(self, tmp_path):
        """Formula expressions must not replace cached-value structure evidence."""
        file_path = tmp_path / "formula-only-tail.xlsx"
        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = "Data"
        worksheet["A100"] = "=1+1"
        workbook.save(file_path)
        workbook.close()

        structure = StructureAnalyzer().analyze(file_path, "Data", force=True)

        assert (structure.data_start_row, structure.data_end_row) == (1, 1)
        assert (structure.data_start_col, structure.data_end_col) == (1, 1)
        assert structure.has_formulas is False

    def test_merged_cell_detection(self, merged_cells_xlsx):
        with MessyWorkbook(merged_cells_xlsx) as wb:
            structure = wb.get_structure("Data")

            assert structure.merged_ranges == [(1, 1, 1, 3)]
            assert structure.header_row == 2
            assert not structure.merged_in_data
            assert not structure.merged_in_headers

    def test_multi_table_detection(self, multi_table_xlsx):
        with MessyWorkbook(multi_table_xlsx) as wb:
            structure = wb.get_structure("Data")

            assert structure.num_tables == 2
            assert structure.blank_rows == [5, 6]
            assert [
                (t["start_row"], t["header_row"], t["end_row"], t["has_header"])
                for t in structure.table_ranges
            ] == [(1, 2, 4, True), (7, 8, 10, True)]

    def test_locale_detection(self, european_xlsx):
        with MessyWorkbook(european_xlsx) as wb:
            structure = wb.get_structure("Data")

            assert structure.detected_locale == "de_DE"
            assert structure.decimal_separator == ","
            assert structure.thousands_separator == "."

    def test_structure_caching(self, sample_xlsx):
        """A normal read uses a cached result and force=True refreshes it."""
        cache = StructureCache()
        analyzer = StructureAnalyzer(cache)
        expected = analyzer.analyze(sample_xlsx, "Data")
        cached = cache.get(sample_xlsx, "Data")
        assert cached == expected
        cached.data_end_row += 5
        cache.put(sample_xlsx, "Data", cached)

        assert analyzer.analyze(sample_xlsx, "Data") == cached
        assert analyzer.analyze(sample_xlsx, "Data", force=True) == expected
        assert cache.get(sample_xlsx, "Data") == expected


@pytest.mark.parametrize(("banner_counts", "separator"), [((0, 1, 2), 2), ((2, 0, 1), 4)])
def test_table_headers_are_local_to_each_region(tmp_path, banner_counts, separator):
    path = tmp_path / "tables.xlsx"
    wb = openpyxl.Workbook()
    sheet = wb.active
    expected = []
    for index, banners in enumerate(banner_counts):
        if index:
            for _ in range(separator):
                sheet.append([])
        for _ in range(banners):
            sheet.append(["Inventory"])
        sheet.append(["Item", "Amount"])
        header = sheet.max_row
        sheet.append([f"SKU{index}", index])
        expected.append((header - banners, header, sheet.max_row))
    wb.save(path)
    wb.close()

    result = StructureAnalyzer().analyze(path, "Sheet")
    assert result.header_row == expected[0][1]
    assert [
        (table["start_row"], table["header_row"], table["end_row"]) for table in result.table_ranges
    ] == expected
