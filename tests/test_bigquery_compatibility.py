"""Tests to ensure output is BigQuery, PyArrow, and Parquet compatible."""

from __future__ import annotations

import re

import openpyxl
import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq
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


class TestBigQueryCorpusCompatibility:
    """Corpus-wide BigQuery identifier and PyArrow export guarantees."""

    def test_sample_file_bq_compatible(self, sample_frames):
        for name, frame in sample_frames.items():
            assert frame.columns.is_unique, name
            for label in frame.columns:
                assert re.fullmatch(r"[a-z_][a-z0-9_]{0,299}", label), (name, label)

    def test_sample_converts_to_arrow(self, sample_frames):
        for frame in sample_frames.values():
            assert_flat_arrow_frame(frame)


@pytest.mark.contract
class TestBigQuerySyntheticContracts:
    """Synthetic BigQuery / Arrow / Parquet export contracts."""

    def test_simple_xlsx_is_bq_compatible(self, tmp_path):
        file_path = tmp_path / "simple.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value", "date"])
        ws.append(["Alice", 100, "2024-01-01"])
        ws.append(["Bob", 200, "2024-01-02"])
        ws.append([None, None, None])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert list(df.columns) == ["name", "value", "date"]
        assert_flat_arrow_frame(df)

    def test_missing_values_and_excel_errors_export_as_arrow_nulls(self, tmp_path):
        file_path = tmp_path / "missing_and_errors.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["label", "value"])
        ws.append(["Alice", 100])
        ws.append(["NA", 200])
        ws.append(["", 300])
        ws.append(["#DIV/0!", 400])
        ws.append(["#N/A", 500])
        ws.append([None, 600])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        table = pa.Table.from_pandas(df, preserve_index=False)
        assert table["label"].to_pylist() == ["Alice", None, None, None, None, None]
        assert table["value"].to_pylist() == [100, 200, 300, 400, 500, 600]

    def test_csv_converts_to_arrow(self, tmp_path):
        sample = tmp_path / "export.csv"
        sample.write_text('Code,Note,Order Total\n1,"A,B",12.5\n2,,14.75\n')
        with MessyWorkbook(sample) as book:
            frame = book.to_dataframe()
        assert frame.columns.tolist() == ["code", "note", "order_total"]
        assert frame["code"].tolist() == [1, 2]
        assert frame["order_total"].tolist() == [12.5, 14.75]
        assert frame["note"].iat[0] == "A,B" and pd.isna(frame["note"].iat[1])
        assert_flat_arrow_frame(frame)

    def test_arrow_and_parquet_roundtrip(self, tmp_path):
        file_path = tmp_path / "roundtrip.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "value", "active"])
        ws.append(["Alice", 100.5, True])
        ws.append(["Bob", 200.75, False])
        ws.append([None, None, None])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert df.to_dict("list") == {
            "name": ["Alice", "Bob"],
            "value": [100.5, 200.75],
            "active": [True, False],
        }
        assert_flat_arrow_frame(df)

        parquet_path = tmp_path / "output.parquet"
        pq.write_table(pa.Table.from_pandas(df, preserve_index=False), parquet_path)
        pd.testing.assert_frame_equal(pq.read_table(parquet_path).to_pandas(), df, check_exact=True)


@pytest.mark.contract
class TestSanitizeColumnNameFunction:
    """Contract table for sanitize_column_name."""

    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            # Basic & punctuation
            ("First Name", "first_name"),
            ("Amount ($)", "amount"),
            ("Sales (Q1-2024)", "sales_q1_2024"),
            ("email@domain", "email_domain"),
            ("price#1", "price_1"),
            ("user.name", "user_name"),
            # camelCase, PascalCase, acronyms
            ("firstName", "first_name"),
            ("FirstName", "first_name"),
            ("createdAt", "created_at"),
            ("isActive", "is_active"),
            ("XMLParser", "xml_parser"),
            ("getHTTPResponse", "get_http_response"),
            ("parseJSON", "parse_json"),
            ("userID", "user_id"),
            ("apiURL", "api_url"),
            ("UPPERCASE", "uppercase"),
            ("first_name", "first_name"),
            # Reserved words & case-insensitivity vs substrings
            ("select", "col_select"),
            ("SELECT", "col_select"),
            ("from", "col_from"),
            ("Where", "col_where"),
            ("order", "col_order"),
            ("group", "col_group"),
            ("having", "col_having"),
            ("join", "col_join"),
            ("union", "col_union"),
            ("limit", "col_limit"),
            ("null", "col_null"),
            ("select_all", "select_all"),
            ("from_date", "from_date"),
            ("order_id", "order_id"),
            # Digit prefixes
            ("123-ID", "col_123_id"),
            ("1st Place", "col_1st_place"),
            ("2024 Revenue", "col_2024_revenue"),
            # Slash abbreviations
            ("P/O No.", "po_no"),
            ("M/C", "mc"),
            ("J/O No.", "jo_no"),
            ("A/C", "ac"),
            ("B/L", "bl"),
            ("field/value", "fieldvalue"),
            ("path/to/file", "pathtofile"),
            # Unicode, whitespace, underscores, empty/None
            ("café", "caf"),
            ("naïve", "na_ve"),
            ("日本語", "unnamed"),
            ("a___b___c", "a_b_c"),
            ("first  name", "first_name"),
            ("__id__", "id"),
            ("  name  ", "name"),
            (None, "unnamed"),
            ("", "unnamed"),
            ("   ", "unnamed"),
            ("nan", "unnamed"),
            ("NaN", "unnamed"),
        ],
    )
    def test_sanitize_column_name_cases(self, raw, expected):
        result = sanitize_column_name(raw)
        assert result == expected
        assert re.fullmatch(r"[a-z_][a-z0-9_]*", result)

    def test_max_length_truncation_strips_trailing_underscore(self):
        assert sanitize_column_name("a" * 350) == "a" * 300
        assert sanitize_column_name("a" * 350, max_length=10) == "a" * 10
        truncated = sanitize_column_name("a" * 299 + "_b", max_length=300)
        assert not truncated.endswith("_") and len(truncated) <= 300


@pytest.mark.contract
class TestSanitizeColumnNamesConfig:
    """Integration contracts for sanitize_column_names, column_renames, and deduplication."""

    def test_default_sanitization_camel_reserved_and_duplicates(self, tmp_path):
        file_path = tmp_path / "headers.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(
            [
                "userId",
                "First Name",
                "select",
                "orderDate",
                "limit",
                "123-ID",
                "Name",
                "NAME",
                "name",
                "日本語",
            ]
        )
        ws.append([1, "Alice", "A", "2024-01-01", 100, "A001", "x", "y", "z", "t"])
        wb.save(file_path)

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()

        assert list(df.columns) == [
            "user_id",
            "first_name",
            "col_select",
            "order_date",
            "col_limit",
            "col_123_id",
            "name",
            "name_1",
            "name_2",
            "unnamed",
        ]
        assert all(re.fullmatch(r"[a-z_][a-z0-9_]*", col) for col in df.columns)

    def test_sanitization_disabled_user_renames_and_normalize_false(self, tmp_path):
        file_path = tmp_path / "config.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["First Name", "Amount ($)", "123-ID"])
        ws.append(["Alice", "100", "A001"])
        wb.save(file_path)

        with MessyWorkbook(file_path, sheet_config=SheetConfig(sanitize_column_names=False)) as mwb:
            assert list(mwb.to_dataframe().columns) == ["First Name", "Amount ($)", "123-ID"]

        with MessyWorkbook(
            file_path,
            sheet_config=SheetConfig(
                sanitize_column_names=True, column_renames={"first_name": "user_name"}
            ),
        ) as mwb:
            assert list(mwb.to_dataframe().columns) == ["user_name", "amount", "col_123_id"]

        with MessyWorkbook(
            file_path, sheet_config=SheetConfig(normalize=False, sanitize_column_names=True)
        ) as mwb:
            assert list(mwb.to_dataframe().columns) == ["first_name", "amount", "col_123_id"]
