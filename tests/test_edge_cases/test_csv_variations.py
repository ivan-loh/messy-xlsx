"""Tests for CSV format variations and edge cases."""

import csv
import io

import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.exceptions import FormatError

pytestmark = pytest.mark.contract


class TestCSVDelimiters:
    """Test various CSV delimiter types."""

    @pytest.mark.parametrize("delimiter", ["|", ";", "\t", ","])
    def test_delimited_columns(self, temp_dir, delimiter):
        path = temp_dir / ("report.tsv" if delimiter == "\t" else "report.csv")
        path.write_text(
            "Name,Age,City\nAlice,30,NYC\nBob,25,LA\n".replace(",", delimiter),
            encoding="utf-8",
        )
        with MessyWorkbook(path) as wb:
            df = wb.to_dataframe()
        assert df.to_dict("list") == {
            "name": ["Alice", "Bob"],
            "age": [30, 25],
            "city": ["NYC", "LA"],
        }

    def test_spaces_in_single_column(self, temp_dir):
        """Spaces in names and addresses are data, not field boundaries."""
        csv_file = temp_dir / "space.csv"
        csv_file.write_text("Street Address\n23 High Street\n18 Park Road\n")
        with MessyWorkbook(csv_file) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "street_address": ["23 High Street", "18 Park Road"]
            }


class TestCSVQuoting:
    """Test CSV quoting and escaping."""

    def test_quoted_fields_with_commas(self, temp_dir):
        csv_file = temp_dir / "quoted.csv"
        csv_file.write_text('Name,Description\n"Smith, John","A ""quoted"" person"\n')
        with MessyWorkbook(csv_file) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "name": ["Smith, John"],
                "description": ['A "quoted" person'],
            }

    @pytest.mark.parametrize("normalize", [True, False])
    def test_quoted_fields_with_newlines(self, temp_dir, normalize):
        csv_file = temp_dir / "newlines.csv"
        csv_file.write_bytes(b'Name,Address\n"Alice","123 Main St\nApt 4"\nBob,London\n')
        config = SheetConfig(normalize_whitespace=normalize)
        with MessyWorkbook(csv_file, sheet_config=config) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "name": ["Alice", "Bob"],
                "address": ["123 Main St Apt 4" if normalize else "123 Main St\nApt 4", "London"],
            }

    @pytest.mark.parametrize("delimiter,other", [("\t", ","), (",", "\t"), (";", "|")])
    @pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16"])
    def test_quoted_delimiters_in_headers_and_data(self, delimiter, other, encoding):
        text = io.StringIO(newline="")
        writer = csv.writer(text, delimiter=delimiter, quoting=csv.QUOTE_ALL)
        heading = other.join(["Region", "Town", "Zone", "Country"])
        address = other.join(["North", "York", "1", "UK"])
        writer.writerows([["Company", heading], ["東京", address], ['A "quoted" field', address]])
        config = SheetConfig(normalize_whitespace=False, sanitize_column_names=False)
        with MessyWorkbook(io.BytesIO(text.getvalue().encode(encoding)), sheet_config=config) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "Company": ["東京", 'A "quoted" field'],
                heading: [address, address],
            }

    def test_embedded_lines_do_not_outvote_consistent_records(self):
        note = "Details\nTeam;Town\nBlue;London\nGold;York\nPink;Paris"
        source = io.BytesIO(f'Note,Qty\n"{note}",2\nOther;West,4\n'.encode())
        config = SheetConfig(normalize_whitespace=False)
        with MessyWorkbook(source, filename="notes.csv", sheet_config=config) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "note": [note, "Other;West"],
                "qty": [2, 4],
            }

    def test_sample_ending_inside_quoted_field_does_not_change_dialect(self):
        note = "Details\nTeam;Town\nBlue;London\nGold;York\n" + "長" * 9000
        source = io.BytesIO(f'Name\tNote\tQty\nAlice\t"{note}"\t2\nBob\tReady\t4\n'.encode())
        with MessyWorkbook(source, sheet_config=SheetConfig(normalize_whitespace=False)) as wb:
            assert wb.to_dataframe().to_dict("list") == {
                "name": ["Alice", "Bob"],
                "note": [note, "Ready"],
                "qty": [2, 4],
            }

    @pytest.mark.parametrize("delimiter,other", [("\t", ","), (",", "\t"), (";", "|"), ("|", ";")])
    @pytest.mark.parametrize("banner", ["", "Sales Report\n"])
    def test_quoted_header_with_unquoted_punctuation_in_data(self, delimiter, other, banner):
        """The same punctuation can appear in quoted headers and unquoted names."""
        columns = ["Company", other.join(['Address "line 1"', "City", "State"])]
        rows = [
            [f"Sample{other} Alpha", f'Seattle "North"{other} WA'],
            [f"Sample{other} Beta", f'Newark "East"{other} NJ'],
        ]
        text = io.StringIO(newline="")
        text.write(banner)
        writer = csv.writer(text, delimiter=delimiter)
        writer.writerow(columns)
        writer.writerows(rows)
        config = SheetConfig(normalize_whitespace=False, sanitize_column_names=False)
        with MessyWorkbook(io.BytesIO(text.getvalue().encode()), sheet_config=config) as wb:
            pd.testing.assert_frame_equal(wb.to_dataframe(), pd.DataFrame(rows, columns=columns))


class TestCSVEncodings:
    """Test different CSV encodings."""

    @pytest.mark.parametrize(
        "encoding,name",
        [("utf-8-sig", "東京"), ("latin-1", "Café"), ("windows-1252", "€50 \u2013 Noël")],
    )
    def test_non_ascii_data_under_detected_encoding(self, temp_dir, encoding, name):
        csv_file = temp_dir / "report.csv"
        csv_file.write_bytes(f"Name,Value\n{name},100\n".encode(encoding))
        with MessyWorkbook(csv_file) as wb:
            assert wb.to_dataframe().to_dict("list") == {"name": [name], "value": [100]}


class TestCSVInconsistent:
    """Test CSV files with inconsistencies."""

    def test_inconsistent_column_counts(self, temp_dir):
        """Short records are padded, over-wide records are warned about and skipped."""
        csv_file = temp_dir / "inconsistent.csv"
        csv_file.write_text("A,B,C\n1,2,3\n4,5\n6,7,8,9\n10,11,12\n")

        with MessyWorkbook(csv_file) as wb, pytest.warns(pd.errors.ParserWarning):
            df = wb.to_dataframe()
        expected = pd.DataFrame({"a": [1, 4, 10], "b": [2, 5, 11], "c": [3, None, 12]})
        pd.testing.assert_frame_equal(df, expected)

    @pytest.mark.parametrize("footer", [0, 1])
    def test_first_overwide_record_does_not_shift_subsequent_rows(self, temp_dir, footer):
        path = temp_dir / "overflow.csv"
        path.write_text(
            "ID,Name,Qty\n001,Alice,10,extra\n002,Bob,20\n003,Charlie,30\n"
            + ("Total,,60\n" if footer else "")
        )
        config = SheetConfig(type_hints={"ID": "TEXT"}, skip_footer=footer)
        with MessyWorkbook(path, sheet_config=config) as wb, pytest.warns(pd.errors.ParserWarning):
            result = wb.to_dataframe()
        assert result.to_dict("list") == {
            "id": ["001", "002", "003"],
            "name": ["Alice", "Bob", "Charlie"],
            "qty": [10, 20, 30],
        }

    def test_unclosed_quoted_field_raises_format_error(self, temp_dir):
        path = temp_dir / "unclosed.csv"
        path.write_text('Name,Note\nAlice,Ready\nBob,"unfinished\nCharlie,OK\n')
        with MessyWorkbook(path) as wb, pytest.raises(FormatError):
            wb.to_dataframe()

    def test_empty_lines_in_csv(self, temp_dir):
        csv_file = temp_dir / "empty_lines.csv"
        csv_file.write_text("A,B\n1,2\n\n3,4\n\n")
        with MessyWorkbook(csv_file) as wb:
            assert wb.to_dataframe().to_dict("list") == {"a": [1, 3], "b": [2, 4]}
