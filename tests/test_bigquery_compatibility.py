"""Tests to ensure output is BigQuery import compatible."""

import re
from pathlib import Path

import pandas as pd
import pyarrow as pa
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig, sanitize_column_name


@pytest.fixture(scope="module")
def sample_frames(sample_file):
    # Request structured failures so that an omitted sheet cannot look like
    # a successful empty conversion. Keep only the current workbook in memory.
    with MessyWorkbook(sample_file) as book:
        frames, errors = book.to_dataframes(include_errors=True)
        assert not errors, [error.to_dict() for error in errors]
        assert list(frames) == book.sheet_names
        return frames


def assert_flat_arrow_frame(frame):
    """The exported table must preserve row order, values, and the null mask."""
    table = pa.Table.from_pandas(frame, preserve_index=False)
    table.validate(full=True)
    assert table.column_names == frame.columns.tolist()
    assert table.num_rows == len(frame)
    for field in table.schema:
        assert not pa.types.is_nested(field.type), field
        assert not pa.types.is_duration(field.type), field
    restored = table.to_pandas()
    pd.testing.assert_frame_equal(frame, restored, check_dtype=False, check_exact=True)


class TestBigQueryCompatibility:
    """Ensure the default output has distinct, portable identifiers."""

    def test_sample_file_bq_compatible(self, sample_frames):
        for name, frame in sample_frames.items():
            assert frame.columns.is_unique, name
            for label in frame.columns:
                assert re.fullmatch(r"[a-z_][a-z0-9_]{0,299}", label), (name, label)

    def test_simple_xlsx_is_bq_compatible(self, tmp_path):
        """Simple XLSX should produce BQ-compatible output."""
        import openpyxl

        file_path = tmp_path / "simple.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value", "date"])
        ws.append(["Alice", 100, "2024-01-01"])
        ws.append(["Bob", 200, "2024-01-02"])
        ws.append([None, None, None])  # Empty row
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert list(df.columns) == ["name", "value", "date"]
        assert_flat_arrow_frame(df)

    def test_missing_values_are_exported_as_nulls(self, tmp_path):
        """All representations of missing text become Arrow nulls."""
        import openpyxl

        file_path = tmp_path / "missing.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value"])
        ws.append(["Alice", 100])
        ws.append(["NA", 200])  # NA should become None
        ws.append(["", 300])  # Empty should become None
        ws.append([None, 400])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        table = pa.Table.from_pandas(df, preserve_index=False)
        assert table["name"].to_pylist() == ["Alice", None, None, None]
        assert table["value"].to_pylist() == [100, 200, 300, 400]

    def test_excel_errors_become_nulls(self, tmp_path):
        """Error cells become Arrow nulls without losing the rest of each row."""
        import openpyxl

        file_path = tmp_path / "errors.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["label", "value"])
        ws.append(["#DIV/0!", 100])  # Error value as string
        ws.append(["#N/A", 200])
        ws.append(["Normal", 300])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        table = pa.Table.from_pandas(df, preserve_index=False)
        assert table["label"].to_pylist() == [None, None, "Normal"]
        assert table["value"].to_pylist() == [100, 200, 300]

    def test_no_complex_types_in_output(self, tmp_path):
        """Output should not contain lists, dicts, or other complex types."""
        import openpyxl

        file_path = tmp_path / "simple.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["id", "name"])
        ws.append([1, "Alice"])
        ws.append([2, "Bob"])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        for col in df.columns:
            for val in df[col].dropna():
                assert not isinstance(val, (list, dict, set, tuple)), (
                    f"Column {col} contains complex type: {type(val)}"
                )


class TestColumnNameNormalization:
    """Test that column names can be made BigQuery compatible."""

    def test_detect_invalid_column_names_when_sanitization_off(self, tmp_path):
        """Should detect column names that are invalid for BigQuery when sanitization is disabled."""
        import openpyxl

        file_path = tmp_path / "names.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["valid_name", "Also Valid", "123invalid", "has-dash", "has space"])
        ws.append([1, 2, 3, 4, 5])
        wb.save(file_path)

        # With sanitization OFF
        config = SheetConfig(sanitize_column_names=False)
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

        assert list(df.columns) == [
            "valid_name",
            "Also Valid",
            "123invalid",
            "has-dash",
            "has space",
        ]
        assert df.iloc[0].tolist() == [1, 2, 3, 4, 5]


class TestSanitizeColumnNameFunction:
    """Test the sanitize_column_name utility function."""

    def test_basic_transformation(self):
        """Test basic column name sanitization."""
        assert sanitize_column_name("First Name") == "first_name"
        assert sanitize_column_name("Amount ($)") == "amount"
        assert sanitize_column_name("Sales (Q1-2024)") == "sales_q1_2024"

    def test_camel_case_to_snake_case(self):
        """camelCase and PascalCase should be converted to snake_case."""
        assert sanitize_column_name("firstName") == "first_name"
        assert sanitize_column_name("lastName") == "last_name"
        assert sanitize_column_name("FirstName") == "first_name"
        assert sanitize_column_name("createdAt") == "created_at"
        assert sanitize_column_name("updatedAt") == "updated_at"
        assert sanitize_column_name("isActive") == "is_active"
        assert sanitize_column_name("hasPermission") == "has_permission"

    def test_camel_case_with_acronyms(self):
        """Acronyms in camelCase should be handled correctly."""
        assert sanitize_column_name("XMLParser") == "xml_parser"
        assert sanitize_column_name("getHTTPResponse") == "get_http_response"
        assert sanitize_column_name("parseJSON") == "parse_json"
        assert sanitize_column_name("userID") == "user_id"
        assert sanitize_column_name("apiURL") == "api_url"

    def test_already_snake_case(self):
        """Already snake_case names should remain unchanged."""
        assert sanitize_column_name("first_name") == "first_name"
        assert sanitize_column_name("created_at") == "created_at"
        assert sanitize_column_name("is_active") == "is_active"

    def test_reserved_words_get_prefix(self):
        """BigQuery reserved words should get 'col_' prefix."""
        assert sanitize_column_name("select") == "col_select"
        assert sanitize_column_name("from") == "col_from"
        assert sanitize_column_name("where") == "col_where"
        assert sanitize_column_name("order") == "col_order"
        assert sanitize_column_name("group") == "col_group"
        assert sanitize_column_name("having") == "col_having"
        assert sanitize_column_name("join") == "col_join"
        assert sanitize_column_name("union") == "col_union"
        assert sanitize_column_name("limit") == "col_limit"
        assert sanitize_column_name("null") == "col_null"

    def test_reserved_words_case_insensitive(self):
        """Reserved word detection should be case-insensitive."""
        assert sanitize_column_name("SELECT") == "col_select"
        assert sanitize_column_name("Select") == "col_select"
        assert sanitize_column_name("FROM") == "col_from"
        assert sanitize_column_name("Where") == "col_where"

    def test_reserved_word_as_part_of_name(self):
        """Reserved words as part of a larger name should NOT get prefix."""
        assert sanitize_column_name("select_all") == "select_all"
        assert sanitize_column_name("from_date") == "from_date"
        assert sanitize_column_name("order_id") == "order_id"
        assert sanitize_column_name("date_created") == "date_created"
        assert sanitize_column_name("user_count") == "user_count"

    def test_digit_prefix(self):
        """Names starting with digits get 'col_' prefix."""
        assert sanitize_column_name("123-ID") == "col_123_id"
        assert sanitize_column_name("1st Place") == "col_1st_place"
        assert sanitize_column_name("2024 Revenue") == "col_2024_revenue"

    def test_special_characters(self):
        """Special characters are replaced with underscores."""
        assert sanitize_column_name("email@domain") == "email_domain"
        assert sanitize_column_name("price#1") == "price_1"
        assert sanitize_column_name("user.name") == "user_name"

    def test_slash_abbreviations_removed(self):
        """Slashes in abbreviations like P/O, M/C, J/O should be removed (not converted to underscore)."""
        # Common Excel abbreviations
        assert sanitize_column_name("P/O No.") == "po_no"
        assert sanitize_column_name("P/O No") == "po_no"
        assert sanitize_column_name("M/C") == "mc"
        assert sanitize_column_name("J/O No.") == "jo_no"
        assert sanitize_column_name("J/O No") == "jo_no"
        assert sanitize_column_name("A/C") == "ac"
        assert sanitize_column_name("B/L") == "bl"
        # Generic slash handling
        assert sanitize_column_name("field/value") == "fieldvalue"
        assert sanitize_column_name("path/to/file") == "pathtofile"

    def test_unicode_characters(self):
        """Unicode characters should be removed (not BigQuery compatible)."""
        assert sanitize_column_name("café") == "caf"
        assert sanitize_column_name("naïve") == "na_ve"
        assert sanitize_column_name("日本語") == "unnamed"

    def test_consecutive_underscores(self):
        """Consecutive underscores should be collapsed."""
        assert sanitize_column_name("a__b") == "a_b"
        assert sanitize_column_name("a___b___c") == "a_b_c"
        assert sanitize_column_name("first  name") == "first_name"

    def test_leading_trailing_underscores(self):
        """Leading/trailing underscores should be stripped."""
        assert sanitize_column_name("_name_") == "name"
        assert sanitize_column_name("__id__") == "id"
        assert sanitize_column_name("  name  ") == "name"

    def test_empty_and_none(self):
        """Empty strings and None should return 'unnamed'."""
        assert sanitize_column_name(None) == "unnamed"
        assert sanitize_column_name("") == "unnamed"
        assert sanitize_column_name("   ") == "unnamed"
        assert sanitize_column_name("nan") == "unnamed"
        assert sanitize_column_name("NaN") == "unnamed"

    def test_lowercase_conversion(self):
        """All names should be converted to lowercase."""
        assert sanitize_column_name("UPPERCASE") == "uppercase"
        assert sanitize_column_name("MixedCase") == "mixed_case"  # camelCase -> snake_case
        assert sanitize_column_name("camelCase") == "camel_case"  # camelCase -> snake_case

    def test_max_length_truncation(self):
        """Names exceeding max_length should be truncated."""
        long_name = "a" * 350
        result = sanitize_column_name(long_name)
        assert len(result) == 300
        assert result == "a" * 300

        # With custom max_length
        result = sanitize_column_name(long_name, max_length=10)
        assert len(result) == 10

    def test_truncation_strips_trailing_underscore(self):
        """Truncation should not leave trailing underscores."""
        name = "a" * 299 + "_b"  # 301 chars, truncates to 300
        result = sanitize_column_name(name, max_length=300)
        assert not result.endswith("_")

    def test_bigquery_pattern_compliance(self):
        """All results should match BigQuery's column name pattern."""
        test_cases = [
            "First Name",
            "Amount ($)",
            "123-ID",
            "Sales (Q1-2024)",
            "column@example.invalid",
            "user.name",
            "UPPERCASE",
            "  spaces  ",
            "_underscore_",
            "normal_name",
            "αβγ",
            "日本語",
        ]
        pattern = re.compile(r"^[a-z_][a-z0-9_]*$")

        for name in test_cases:
            result = sanitize_column_name(name)
            if result != "unnamed":  # unnamed is also valid
                assert pattern.match(result), (
                    f"'{name}' -> '{result}' doesn't match BigQuery pattern"
                )


class TestSanitizeColumnNamesConfig:
    """Test the sanitize_column_names config option."""

    def test_sanitization_enabled_by_default(self, tmp_path):
        """Sanitization should be enabled by default."""
        import openpyxl

        file_path = tmp_path / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["First Name", "Amount ($)", "123-ID"])
        ws.append(["Alice", 100, "A001"])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert list(df.columns) == ["first_name", "amount", "col_123_id"]

    def test_sanitization_can_be_disabled(self, tmp_path):
        """Sanitization can be disabled via config."""
        import openpyxl

        file_path = tmp_path / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["First Name", "Amount ($)", "123-ID"])
        ws.append(["Alice", 100, "A001"])
        wb.save(file_path)

        config = SheetConfig(sanitize_column_names=False)
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

        # Original names preserved
        assert list(df.columns) == ["First Name", "Amount ($)", "123-ID"]

    def test_user_renames_take_precedence(self, tmp_path):
        """User-specified column_renames should override sanitization."""
        import openpyxl

        file_path = tmp_path / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["First Name", "Amount ($)"])
        ws.append(["Alice", 100])
        wb.save(file_path)

        config = SheetConfig(
            sanitize_column_names=True,
            column_renames={"first_name": "user_name"},  # Rename after sanitization
        )
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

        assert "user_name" in df.columns
        assert "amount" in df.columns

    def test_duplicate_column_handling(self, tmp_path):
        """Duplicate column names after sanitization should get suffixes."""
        import openpyxl

        file_path = tmp_path / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        # These will all become "name" after sanitization
        ws.append(["Name", "NAME", "name"])
        ws.append(["Alice", "Bob", "Charlie"])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        # Should have unique names
        assert len(set(df.columns)) == 3
        assert "name" in df.columns
        assert "name_1" in df.columns
        assert "name_2" in df.columns

    def test_all_columns_match_bigquery_pattern(self, tmp_path):
        """All sanitized columns should match BigQuery's pattern."""
        import openpyxl

        file_path = tmp_path / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["First Name", "Amount ($)", "123-ID", "日本語", "café", "email@domain"])
        ws.append(["Alice", 100, "A001", "test", "test", "test"])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        pattern = re.compile(r"^[a-z_][a-z0-9_]*$")
        for col in df.columns:
            assert pattern.match(col), f"Column '{col}' doesn't match BigQuery pattern"

    def test_sanitization_works_with_normalization_disabled(self, tmp_path):
        """Sanitization should work even when normalization is disabled."""
        import openpyxl

        file_path = tmp_path / "test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["First Name", "Amount"])
        ws.append(["Alice", "100"])
        wb.save(file_path)

        config = SheetConfig(normalize=False, sanitize_column_names=True)
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()

        # Columns should still be sanitized
        assert list(df.columns) == ["first_name", "amount"]

    def test_camelcase_columns_in_real_file(self, tmp_path):
        """Convert generated camelCase headers to snake_case."""
        import openpyxl

        file_path = tmp_path / "camel.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["firstName", "lastName", "emailAddress", "createdAt"])
        ws.append(["Sample", "One", "one@example.invalid", "2024-01-01"])
        ws.append(["Sample", "Two", "two@example.invalid", "2024-01-02"])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        expected_columns = ["first_name", "last_name", "email_address", "created_at"]
        assert list(df.columns) == expected_columns

    def test_reserved_word_columns_in_real_file(self, tmp_path):
        """Reserved word columns should get 'col_' prefix for easy querying."""
        import openpyxl

        file_path = tmp_path / "reserved.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["select", "from", "where", "having", "order"])
        ws.append(["A", "B", "C", "D", 1])
        ws.append(["E", "F", "G", "H", 2])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        expected_columns = ["col_select", "col_from", "col_where", "col_having", "col_order"]
        assert list(df.columns) == expected_columns

    def test_mixed_camelcase_and_reserved_words(self, tmp_path):
        """Test combination of camelCase conversion and reserved word handling."""
        import openpyxl

        file_path = tmp_path / "mixed.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        # Mix of camelCase, reserved words, spaces, and normal names
        ws.append(["userId", "First Name", "select", "orderDate", "limit"])
        ws.append([1, "Alice", "A", "2024-01-01", 100])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        expected = ["user_id", "first_name", "col_select", "order_date", "col_limit"]
        assert list(df.columns) == expected


class TestPyArrowConversion:
    def test_sample_converts_to_arrow(self, sample_frames):
        for frame in sample_frames.values():
            assert_flat_arrow_frame(frame)

    @pytest.mark.parametrize(
        "sample",
        [
            pytest.param(None, id="generated"),
            *sorted((Path(__file__).parent / "samples").glob("*.csv")),
        ],
    )
    def test_csv_converts_to_arrow(self, sample, tmp_path):
        generated = sample is None
        if generated:
            sample = tmp_path / "export.csv"
            sample.write_text('Code,Note,Order Total\n1,"A,B",12.5\n2,,14.75\n')
        with MessyWorkbook(sample) as book:
            frame = book.to_dataframe()
        assert not frame.empty
        if generated:
            assert frame.columns.tolist() == ["code", "note", "order_total"]
            assert frame["code"].tolist() == [1, 2]
            assert frame["order_total"].tolist() == [12.5, 14.75]
            assert frame["note"].iat[0] == "A,B" and pd.isna(frame["note"].iat[1])
        assert_flat_arrow_frame(frame)

    def test_arrow_roundtrip(self, tmp_path):
        """Data should survive Arrow roundtrip without corruption."""
        import openpyxl

        file_path = tmp_path / "roundtrip.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value", "active"])
        ws.append(["Alice", 100, True])
        ws.append(["Bob", 200.5, False])
        ws.append([None, None, None])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df_original = mwb.to_dataframe()

        assert df_original.to_dict("list") == {
            "name": ["Alice", "Bob"],
            "value": [100, 200.5],
            "active": [True, False],
        }
        assert_flat_arrow_frame(df_original)

    def test_parquet_export(self, tmp_path):
        """Data should be exportable to Parquet (BigQuery's preferred format)."""
        import openpyxl

        file_path = tmp_path / "export.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["id", "name", "amount"])
        ws.append([1, "Alice", 100.50])
        ws.append([2, "Bob", 200.75])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        # Export to Parquet (BigQuery's preferred format)
        parquet_path = tmp_path / "output.parquet"
        table = pa.Table.from_pandas(df, preserve_index=False)

        # Write to Parquet
        import pyarrow.parquet as pq

        pq.write_table(table, parquet_path)

        # Read back and verify
        table_read = pq.read_table(parquet_path)
        df_read = table_read.to_pandas()

        pd.testing.assert_frame_equal(df_read, df, check_exact=True)
