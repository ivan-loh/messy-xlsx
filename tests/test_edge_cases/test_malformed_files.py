"""Tests for edge cases with malformed or unusual files."""

from io import BytesIO

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.exceptions import FormatError

pytestmark = pytest.mark.contract


class TestEmptyFiles:
    """Test handling of empty files."""

    def test_empty_xlsx_file(self, temp_dir):
        """Test parsing completely empty XLSX file."""
        empty_file = temp_dir / "empty.xlsx"
        empty_file.write_bytes(b"")

        with pytest.raises(FormatError) as caught:
            MessyWorkbook(empty_file)
        assert caught.value.context["file_path"] == str(empty_file)

    def test_empty_sheet(self, temp_dir):
        """Test parsing XLSX with empty sheet."""
        file_path = temp_dir / "empty_sheet.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Empty"
        # Don't add any data
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe("Empty")
            assert df.shape == (0, 0)


class TestHeaderOnlyFiles:
    """Test files with only headers, no data."""

    def test_header_only_file(self, temp_dir):
        """Test file with headers but no data rows."""
        file_path = temp_dir / "header_only.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Name", "Age", "City"])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            # Disable normalization and sanitization to preserve original column names
            config = SheetConfig(
                auto_detect=False, header_rows=1, normalize=False, sanitize_column_names=False
            )
            df = mwb.to_dataframe(config=config)
            assert len(df) == 0
            assert list(df.columns) == ["Name", "Age", "City"]


class TestDataOnlyFiles:
    """Test files with data but no headers."""

    def test_data_only_no_header(self, temp_dir):
        """Test file with data but no clear header row."""
        file_path = temp_dir / "data_only.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([1, 2, 3])
        ws.append([4, 5, 6])
        ws.append([7, 8, 9])
        wb.save(file_path)
        wb.close()

        config = SheetConfig(header_detection_mode="manual", skip_rows=0, header_rows=0)

        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()
            assert list(df.columns) == ["col_0", "col_1", "col_2"]
            assert df.values.tolist() == [[1, 2, 3], [4, 5, 6], [7, 8, 9]]


class TestAllBlankRows:
    """Test files with all blank rows."""

    def test_all_blank_rows(self, temp_dir):
        """Test file with only blank rows."""
        file_path = temp_dir / "all_blank.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        for _ in range(10):
            ws.append([None, None, None])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe()
            assert df.shape == (0, 0)


class TestSingleCellFile:
    """Test file with just one cell."""

    def test_single_cell(self, temp_dir):
        """Test file with only one cell."""
        file_path = temp_dir / "single.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "OnlyCell"
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            structure = mwb.get_structure()
            assert structure.data_start_row == 1
            assert structure.data_end_row == 1
            config = SheetConfig(auto_detect=False, header_rows=0)
            assert mwb.to_dataframe(config=config).to_dict("list") == {"col_0": ["OnlyCell"]}


class TestCorruptedFiles:
    """Test handling of corrupted files."""

    def test_corrupted_zip(self, temp_dir):
        """Test corrupted ZIP/XLSX file."""
        file_path = temp_dir / "corrupted.xlsx"
        file_path.write_bytes(b"PK\x03\x04" + b"corrupted data" * 100)

        with pytest.raises(FormatError) as caught:
            MessyWorkbook(file_path)
        assert caught.value.context["file_path"] == str(file_path)

    def test_not_a_zip(self, temp_dir):
        """Test file that claims to be XLSX but isn't."""
        file_path = temp_dir / "fake.xlsx"
        file_path.write_text("This is not an Excel file")

        with pytest.raises(FormatError) as caught:
            MessyWorkbook(file_path)
        assert caught.value.context["file_path"] == str(file_path)

    def test_truncated_valid_xlsx_stream_raises_format_error_and_restores_cursor(self):
        """Mid-ZIP truncated XLSX stream raises FormatError without closing or shifting cursor."""
        wb = openpyxl.Workbook()
        wb.active.append(["Name", "Value"])
        wb.active.append(["Alpha", 1])
        buf = BytesIO()
        wb.save(buf)
        wb.close()
        truncated = BytesIO(buf.getvalue()[: len(buf.getvalue()) // 2])
        truncated.seek(4)

        with pytest.raises(FormatError):
            MessyWorkbook(truncated, filename="truncated.xlsx")
        assert not truncated.closed and truncated.tell() == 4

    def test_truncated_valid_xls_stream_raises_format_error_and_restores_cursor(self):
        """Mid-OLE2 truncated XLS stream raises FormatError without closing or shifting cursor."""
        xlwt = pytest.importorskip("xlwt")
        wb = xlwt.Workbook()
        ws = wb.add_sheet("Data")
        ws.write(0, 0, "Name")
        ws.write(1, 0, "Alpha")
        buf = BytesIO()
        wb.save(buf)
        raw = buf.getvalue()
        truncated = BytesIO(raw[: len(raw) // 2])
        truncated.seek(3)

        with pytest.raises(FormatError):
            MessyWorkbook(truncated, filename="truncated.xls")
        assert not truncated.closed and truncated.tell() == 3

    def test_bom_only_csv_stream_raises_format_error_and_restores_cursor(self):
        """UTF-8 BOM-only CSV stream raises typed FormatError and restores cursor."""
        stream = BytesIO(b"\xef\xbb\xbf")
        stream.seek(1)
        with pytest.raises(FormatError), MessyWorkbook(stream, filename="bom_only.csv") as mwb:
            mwb.to_dataframe()
        assert not stream.closed and stream.tell() == 1


class TestSpecialCharacters:
    """Test files with special characters."""

    def test_unicode_headers(self, temp_dir):
        """Test headers with unicode characters."""
        file_path = temp_dir / "unicode.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["名前", "年齢", "都市", "Straße", "café"])
        ws.append(["太郎", 30, "東京", "Berlin", "Paris"])
        wb.save(file_path)
        wb.close()

        # Disable sanitization to preserve Unicode headers
        config = SheetConfig(sanitize_column_names=False)
        with MessyWorkbook(file_path, sheet_config=config) as mwb:
            df = mwb.to_dataframe()
            assert list(df.columns) == ["名前", "年齢", "都市", "Straße", "café"]
            assert df.values.tolist() == [["太郎", 30, "東京", "Berlin", "Paris"]]

    @pytest.mark.parametrize("normalize_whitespace", [True, False])
    def test_special_char_data(self, temp_dir, normalize_whitespace):
        """Test data with newlines and special characters."""
        file_path = temp_dir / "special.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Text"])
        ws.append(["Line1\nLine2\nLine3"])
        ws.append(["Tab\tSeparated"])
        ws.append(['Quote"Inside'])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe(config=SheetConfig(normalize_whitespace=normalize_whitespace))
            expected = (
                ["Line1 Line2 Line3", "Tab Separated"]
                if normalize_whitespace
                else ["Line1\nLine2\nLine3", "Tab\tSeparated"]
            )
            assert df.to_dict("list") == {"text": [*expected, 'Quote"Inside']}
