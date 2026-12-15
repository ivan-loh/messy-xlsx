"""Regression tests for previously found bugs."""

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig


class TestRegressionBugs:
    """Tests for specific bugs found in production."""

    def test_header_detection_with_metadata_rows(self, temp_dir):
        """Regression: Headers after metadata rows should be detected."""
        file_path = temp_dir / "metadata_header.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Company Report"])
        ws.append(["Generated: 2024-01-01"])
        ws.append([])
        ws.append(["Name", "Value"])
        ws.append(["Alice", 100])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            structure = mwb.get_structure()

            # Should detect row 4 as header
            assert structure.header_row == 4
            assert structure.header_confidence >= 0.7
            assert mwb.to_dataframe().to_dict("list") == {"name": ["Alice"], "value": [100]}

    def test_european_numbers_not_corrupted(self, temp_dir):
        """Regression: European numbers should parse correctly with locale."""
        file_path = temp_dir / "european.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Amount"])
        ws.append(["1.234,56"])  # European format: 1234.56
        ws.append(["(12.345,67)"])
        ws.append(["0,01"])
        wb.save(file_path)
        wb.close()

        config = SheetConfig(locale="de_DE")

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

            # Must be numeric — not left as text
            assert pd.api.types.is_numeric_dtype(df["amount"]), (
                f"European number was not converted to numeric (dtype={df['amount'].dtype})"
            )
            # Must be 1234.56, not corrupted to 1.23456 or 123456
            assert df["amount"].tolist() == pytest.approx([1234.56, -12345.67, 0.01], abs=1e-9)

    def test_comma_decimal_not_corrupted(self, temp_dir):
        """Regression: comma-decimal '1,23' with de_DE locale must become 1.23, not 123."""
        file_path = temp_dir / "comma_decimal.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Amount"])
        ws.append(["1,23"])
        ws.append(["4,56"])
        wb.save(file_path)
        wb.close()

        config = SheetConfig(locale="de_DE")

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

            assert pd.api.types.is_numeric_dtype(df["amount"]), (
                f"Comma-decimal was not converted to numeric (dtype={df['amount'].dtype})"
            )
            assert df["amount"].tolist() == pytest.approx([1.23, 4.56])

    def test_merged_title_preserves_column_headers_and_data(self, temp_dir):
        """A merged report title must stay out of the column names and data."""
        file_path = temp_dir / "merged_regression.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "Merged"
        ws.merge_cells("A1:C1")
        ws.append(["X", "Y", "Z"])
        ws.append([1, 2, 3])
        ws.append([4, 5, 6])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            assert mwb.get_structure().header_row == 2
            df = mwb.to_dataframe()
            expected = pd.DataFrame({"x": [1, 4], "y": [2, 5], "z": [3, 6]})
            pd.testing.assert_frame_equal(df, expected)

    def test_hidden_rows_excluded_by_default(self, temp_dir):
        """Regression: Hidden rows should be excluded."""
        file_path = temp_dir / "hidden.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        ws.append([1, 2])
        ws.append([3, 4])  # Will be hidden
        ws.append([5, 6])

        # Hide row 3
        ws.row_dimensions[3].hidden = True

        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()
            pd.testing.assert_frame_equal(df, pd.DataFrame({"a": [1, 5], "b": [2, 6]}))
