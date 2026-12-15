"""Tests for v0.3.0 fixes.

Tests for:
1. Date parsing fix - integers not converted to dates
2. BytesIO/file-like object support
3. Normalization toggle
4. Pandas deprecation warnings
"""

import io

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig


class TestDateParsingFix:
    """Tests for the aggressive date parsing fix."""

    def test_integer_column_not_converted_to_date(self, temp_dir):
        """Integer columns like Total_Transactions should stay as integers."""
        file_path = temp_dir / "sales_summary.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Date", "Total_Transactions", "Unique_Customers", "Revenue"])
        ws.append(["2024-01-01", 211, 142, 15000.50])
        ws.append(["2024-01-02", 198, 128, 14200.75])
        ws.append(["2024-01-03", 256, 175, 18500.25])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

            assert df["date"].tolist() == [pd.Timestamp(2024, 1, day) for day in (1, 2, 3)]
            assert df["total_transactions"].tolist() == [211, 198, 256]
            assert df["unique_customers"].tolist() == [142, 128, 175]
            assert df["revenue"].tolist() == [15000.50, 14200.75, 18500.25]

    def test_count_column_not_converted_to_date(self, temp_dir):
        """Columns with 'count' in the name should not be converted."""
        file_path = temp_dir / "counts.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["item_count", "order_count", "user_count"])
        ws.append([100, 50, 25])
        ws.append([200, 75, 35])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

            expected = pd.DataFrame(
                {"item_count": [100, 200], "order_count": [50, 75], "user_count": [25, 35]}
            )
            pd.testing.assert_frame_equal(df, expected)

    def test_actual_date_column_is_converted(self, temp_dir):
        """Columns with date-like names should still be converted."""
        file_path = temp_dir / "dates.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["order_date", "created_timestamp", "value"])
        ws.append(["2024-01-01", "2024-01-01 10:00:00", 100])
        ws.append(["2024-01-02", "2024-01-02 11:00:00", 200])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

            # Text date columns should be converted to datetime
            assert pd.api.types.is_datetime64_any_dtype(df["order_date"])
            assert pd.api.types.is_datetime64_any_dtype(df["created_timestamp"])
            assert df["order_date"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
            assert df["created_timestamp"].tolist() == [
                pd.Timestamp(2024, 1, 1, 10),
                pd.Timestamp(2024, 1, 2, 11),
            ]

    def test_year_column_not_converted_to_date(self, temp_dir):
        """Regression: numeric 'year' column must stay numeric, not become serial dates."""
        file_path = temp_dir / "year_column.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["year", "month", "day", "value"])
        ws.append([2024, 1, 15, 100])
        ws.append([2025, 2, 20, 200])
        ws.append([2022, 12, 25, 300])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

            assert df.to_dict("list") == {
                "year": [2024, 2025, 2022],
                "month": [1, 2, 12],
                "day": [15, 20, 25],
                "value": [100, 200, 300],
            }

    def test_explicit_timestamp_hint_converts_numeric(self, temp_dir):
        """Explicit TIMESTAMP hint should convert numeric values to dates."""
        file_path = temp_dir / "explicit_dates.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["serial", "value"])
        ws.append([45292, 100])  # Excel serial date for 2024-01-01
        ws.append([45293, 200])  # Excel serial date for 2024-01-02
        wb.save(file_path)
        wb.close()

        # A date-like column name would mask a broken hint.
        with MessyWorkbook(file_path) as mwb:
            assert mwb.to_dataframe()["serial"].tolist() == [45292, 45293]

        config = SheetConfig(type_hints={"serial": "TIMESTAMP"})

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

            assert pd.api.types.is_datetime64_any_dtype(df["serial"])
            assert df["serial"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
            assert df["value"].tolist() == [100, 200]


class TestBytesIOSupport:
    """Tests for BytesIO/file-like object support."""

    def test_read_from_bytesio(self, temp_dir):
        """Should be able to read from BytesIO object."""
        # Create a file first
        file_path = temp_dir / "test.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Name", "Value"])
        ws.append(["Alice", 100])
        ws.append(["Bob", 200])
        wb.save(file_path)
        wb.close()

        # Read as bytes and create BytesIO
        with open(file_path, "rb") as f:
            content = f.read()

        buffer = io.BytesIO(content)

        # Should work with BytesIO
        with MessyWorkbook(buffer) as mwb:
            df = mwb.to_dataframe()
            assert df.to_dict("list") == {"name": ["Alice", "Bob"], "value": [100, 200]}

    def test_read_from_bytesio_with_filename_hint(self, temp_dir):
        """Should accept filename hint for format detection."""
        file_path = temp_dir / "test.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        ws.append([1, 2])
        wb.save(file_path)
        wb.close()

        with open(file_path, "rb") as f:
            content = f.read()

        buffer = io.BytesIO(content)

        with MessyWorkbook(buffer, filename="data.xlsx") as mwb:
            assert mwb.format_type == "xlsx"

    def test_bytesio_repr(self, temp_dir):
        """Repr should work for BytesIO input."""
        file_path = temp_dir / "test.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        wb.save(file_path)
        wb.close()

        with open(file_path, "rb") as f:
            content = f.read()

        # Without filename hint
        buffer = io.BytesIO(content)
        with MessyWorkbook(buffer) as mwb:
            assert "<stream>" in repr(mwb)

        # With filename hint
        buffer = io.BytesIO(content)
        with MessyWorkbook(buffer, filename="myfile.xlsx") as mwb:
            assert "myfile.xlsx" in repr(mwb)

    def test_bytesio_file_path_is_none(self, temp_dir):
        """file_path property should be None for BytesIO input."""
        file_path = temp_dir / "test.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        wb.save(file_path)
        wb.close()

        with open(file_path, "rb") as f:
            content = f.read()

        buffer = io.BytesIO(content)

        with MessyWorkbook(buffer) as mwb:
            assert mwb.file_path is None
            assert mwb.source is buffer

    def test_bytesio_multiple_reads(self, temp_dir):
        """Should be able to read multiple times from same BytesIO."""
        file_path = temp_dir / "multisheet.xlsx"

        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Sheet1"
        ws1.append(["A", "B"])
        ws1.append([1, 2])

        ws2 = wb.create_sheet("Sheet2")
        ws2.append(["C", "D"])
        ws2.append([3, 4])

        wb.save(file_path)
        wb.close()

        with open(file_path, "rb") as f:
            content = f.read()

        buffer = io.BytesIO(content)

        with MessyWorkbook(buffer) as mwb:
            df1 = mwb.to_dataframe(sheet="Sheet1")
            df2 = mwb.to_dataframe(sheet="Sheet2")

            assert df1.to_dict("list") == {"a": [1], "b": [2]}
            assert df2.to_dict("list") == {"c": [3], "d": [4]}
            pd.testing.assert_frame_equal(mwb.to_dataframe(sheet="Sheet1"), df1)


class TestNormalizationToggle:
    """Tests for normalization toggle options."""

    def test_normalize_disabled(self, temp_dir):
        """normalize=False should disable all normalization."""
        file_path = temp_dir / "raw.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Number", "Date"])
        ws.append(["  1,234.56  ", "2024-01-01"])
        wb.save(file_path)
        wb.close()

        # Also disable sanitization to preserve original column names
        config = SheetConfig(normalize=False, sanitize_column_names=False)

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

            # Should be raw string values
            assert df["Number"].iloc[0] == "  1,234.56  "  # Whitespace preserved
            assert df["Date"].iloc[0] == "2024-01-01"  # Not converted to datetime

    def test_normalize_dates_disabled(self, temp_dir):
        """normalize_dates=False should prevent date conversion."""
        file_path = temp_dir / "dates.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["date_column"])
        ws.append(["2024-01-01"])
        ws.append(["2024-01-02"])
        wb.save(file_path)
        wb.close()

        config = SheetConfig(normalize_dates=False)

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

            assert df["date_column"].tolist() == ["2024-01-01", "2024-01-02"]

    def test_normalize_numbers_disabled(self, temp_dir):
        """normalize_numbers=False should prevent number parsing."""
        file_path = temp_dir / "numbers.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["amount"])
        ws.append(["1,234.56"])
        ws.append(["$2,345.67"])
        wb.save(file_path)
        wb.close()

        config = SheetConfig(normalize_numbers=False)

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

            assert df["amount"].tolist() == ["1,234.56", "$2,345.67"]

    def test_normalize_whitespace_disabled(self, temp_dir):
        """normalize_whitespace=False should preserve whitespace."""
        file_path = temp_dir / "whitespace.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["text", "amount"])
        ws.append(["  hello  world  ", "1,234.56"])
        ws.append(["a\t\tb\nc", "5.67"])
        wb.save(file_path)
        wb.close()

        config = SheetConfig(normalize_whitespace=False)

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()
            assert df["text"].tolist() == ["  hello  world  ", "a\t\tb\nc"]
            assert df["amount"].tolist() == [1234.56, 5.67]

    def test_all_normalization_enabled_by_default(self, temp_dir):
        """Default config should enable all normalization."""
        file_path = temp_dir / "data.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["date", "amount", "note"])
        ws.append(["2024-01-01", "1,234.56", "  hello  world  "])
        wb.save(file_path)
        wb.close()

        config = SheetConfig()

        assert config.normalize is True
        assert config.normalize_dates is True
        assert config.normalize_numbers is True
        assert config.normalize_whitespace is True
        with MessyWorkbook(file_path) as mwb:
            assert mwb.to_dataframe().to_dict("list") == {
                "date": [pd.Timestamp(2024, 1, 1)],
                "amount": [1234.56],
                "note": ["hello world"],
            }


class TestPandasDeprecationFixes:
    """Tests to ensure no deprecation warnings with pandas 2.x."""

    def test_no_infer_datetime_format_warning(self, temp_dir):
        """Should not produce infer_datetime_format deprecation warning."""
        import warnings

        file_path = temp_dir / "dates.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["date"])
        ws.append(["2024-01-01"])
        ws.append(["2024/01/02"])
        ws.append(["Jan 3, 2024"])
        wb.save(file_path)
        wb.close()

        with warnings.catch_warnings(record=True) as w:
            warnings.simplefilter("always")

            with MessyWorkbook(file_path) as mwb:
                assert mwb.to_dataframe()["date"].tolist() == [
                    pd.Timestamp(2024, 1, day) for day in (1, 2, 3)
                ]

            # Filter for the specific deprecation
            datetime_warnings = [
                warning for warning in w if "infer_datetime_format" in str(warning.message)
            ]
            assert len(datetime_warnings) == 0, f"Found warnings: {datetime_warnings}"


class TestColumnNamePatternMatching:
    """Tests for column name pattern matching in date detection."""

    @pytest.mark.parametrize(
        "column_name,should_be_date",
        [
            # Date-like names (should be converted if values look like dates)
            ("date", True),
            ("created_at", True),
            ("updated_time", True),
            ("birth_date", True),
            ("start_date", True),
            ("end_date", True),
            # Standalone temporal component names (numeric, not dates)
            ("year", False),
            ("month", False),
            ("day", False),
            ("fiscal_year", False),
            # Non-date names (should NOT be converted even if values are in range)
            ("count", False),
            ("total", False),
            ("quantity", False),
            ("transaction_id", False),
            ("user_count", False),
            ("order_total", False),
            ("item_qty", False),
            ("price", False),
            ("amount", False),
            ("score", False),
            ("rank", False),
            ("age", False),
        ],
    )
    def test_column_name_date_detection(self, temp_dir, column_name, should_be_date):
        """Test that column names affect date detection for numeric values."""
        file_path = temp_dir / f"test_{column_name}.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([column_name])
        ws.append([100])  # Value in Excel date range
        ws.append([200])
        ws.append([300])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

            assert pd.api.types.is_datetime64_any_dtype(df[column_name]) == should_be_date
            if should_be_date:
                assert df[column_name].tolist() == [
                    pd.Timestamp(1900, 4, 9),
                    pd.Timestamp(1900, 7, 18),
                    pd.Timestamp(1900, 10, 26),
                ]
            else:
                assert df[column_name].tolist() == [100, 200, 300]


class TestIncludeHiddenRows:
    """Tests for include_hidden parameter to read filtered/hidden Excel rows."""

    def test_hidden_rows_excluded_by_default(self, temp_dir):
        """Hidden rows should be excluded by default (include_hidden=False)."""
        file_path = temp_dir / "hidden.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value"])
        ws.append(["Alice", 100])
        ws.append(["Bob", 200])  # This row will be hidden
        ws.append(["Charlie", 300])
        # Hide row 3 (Bob's row)
        ws.row_dimensions[3].hidden = True
        wb.save(file_path)
        wb.close()

        # Default behavior: exclude hidden rows
        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert df.to_dict("list") == {"name": ["Alice", "Charlie"], "value": [100, 300]}

    def test_include_hidden_reads_all_rows(self, temp_dir):
        """include_hidden=True should read all rows including hidden ones."""
        file_path = temp_dir / "hidden.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value"])
        ws.append(["Alice", 100])
        ws.append(["Bob", 200])  # This row will be hidden
        ws.append(["Charlie", 300])
        # Hide row 3 (Bob's row)
        ws.row_dimensions[3].hidden = True
        wb.save(file_path)
        wb.close()

        # With include_hidden=True
        config = SheetConfig(include_hidden=True)
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

        assert df.to_dict("list") == {
            "name": ["Alice", "Bob", "Charlie"],
            "value": [100, 200, 300],
        }

    def test_multiple_hidden_rows(self, temp_dir):
        """Multiple hidden rows should all be excluded by default."""
        file_path = temp_dir / "multi_hidden.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["id", "status"])
        for i in range(1, 11):
            ws.append([i, "active" if i % 2 == 0 else "inactive"])

        # Hide all odd rows (inactive ones)
        for row_idx in range(2, 12):  # Data starts at row 2
            if (row_idx - 1) % 2 == 1:  # Odd IDs
                ws.row_dimensions[row_idx].hidden = True

        wb.save(file_path)
        wb.close()

        # Default: exclude hidden
        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert df.to_dict("list") == {"id": [2, 4, 6, 8, 10], "status": ["active"] * 5}

        # With include_hidden=True
        config = SheetConfig(include_hidden=True)
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df_all = mwb.to_dataframe()

        assert df_all.to_dict("list") == {
            "id": list(range(1, 11)),
            "status": ["inactive", "active"] * 5,
        }
