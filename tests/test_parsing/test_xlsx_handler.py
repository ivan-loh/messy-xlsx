"""Unit tests for XLSXHandler."""

import pandas as pd
import pytest

from messy_xlsx.parsing import ParseOptions, XLSXHandler


class TestXLSXHandler:
    """Test XLSX file parsing."""

    def test_can_handle_xlsx(self):
        """Test handler recognizes XLSX format."""
        handler = XLSXHandler()

        assert handler.can_handle("xlsx") is True
        assert handler.can_handle("xlsm") is True
        assert handler.can_handle("xls") is False
        assert handler.can_handle("csv") is False

    def test_parse_simple_xlsx(self, sample_xlsx):
        """Test parsing simple XLSX file."""
        handler = XLSXHandler()
        options = ParseOptions()

        df = handler.parse(sample_xlsx, "Data", options)

        assert df.to_dict("list") == {
            "Name": ["Alice", "Bob", "Charlie"],
            "Age": [30, 25, 35],
            "City": ["New York", "Los Angeles", "Chicago"],
        }

    def test_get_sheet_names(self, sample_xlsx):
        """Test getting sheet names."""
        handler = XLSXHandler()

        sheet_names = handler.get_sheet_names(sample_xlsx)

        assert sheet_names == ["Data"]

    def test_validate_file(self, sample_xlsx):
        """Test file validation."""
        handler = XLSXHandler()

        is_valid, error = handler.validate(sample_xlsx)

        assert is_valid is True
        assert error is None

    def test_handle_merged_cells(self, merged_cells_xlsx):
        """Test handling merged cells."""
        handler = XLSXHandler()
        options = ParseOptions(merge_strategy="fill", header_rows=2)

        df = handler.parse(merged_cells_xlsx, "Data", options)

        assert df.to_dict("list") == {
            "Sales Report__Region": ["North", "South"],
            "Sales Report__Q1": [100, 200],
            "Sales Report__Q2": [150, 250],
        }

    @pytest.mark.parametrize("data_only", [False, True])
    def test_skip_metadata_and_read_formulas(self, messy_xlsx, data_only):
        """Uncached formulas have empty values unless formula text is requested."""
        options = ParseOptions(skip_rows=3, data_only=data_only)
        actual = XLSXHandler().parse(messy_xlsx, "Report", options)
        expected = pd.DataFrame(
            [
                ["Widget A", 1000, 1200, None if data_only else "=B5+C5"],
                ["Widget B", 800, 950, None if data_only else "=B6+C6"],
                [None] * 4,
                [
                    "Grand Total",
                    *([None] * 3 if data_only else ["=SUM(B5:B6)", "=SUM(C5:C6)", "=SUM(D5:D6)"]),
                ],
            ],
            columns=["Product", "Q1 Sales", "Q2 Sales", "Total"],
        )
        pd.testing.assert_frame_equal(actual, expected, check_exact=True)
