"""Tests for XLS file handler."""

import io

import pytest

from messy_xlsx.exceptions import FormatError
from messy_xlsx.parsing.base_handler import ParseOptions
from messy_xlsx.parsing.xls_handler import XLSHandler


def _create_xls(data, sheet_name="Sheet1", **extra_sheets):
    """Create an XLS file in memory using xlwt."""
    xlwt = pytest.importorskip("xlwt")
    wb = xlwt.Workbook()
    for name, rows in [(sheet_name, data), *extra_sheets.items()]:
        ws = wb.add_sheet(name)
        for row_idx, row in enumerate(rows):
            for col_idx, val in enumerate(row):
                ws.write(row_idx, col_idx, val)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _create_xls_file(path, data, sheet_name="Sheet1", **extra_sheets):
    """Create an XLS file on disk."""
    path.write_bytes(_create_xls(data, sheet_name, **extra_sheets).getvalue())


class TestXLSHandler:
    """Test XLS format handler."""

    def setup_method(self):
        self.handler = XLSHandler()

    def test_can_handle(self):
        assert self.handler.can_handle("xls") is True
        assert self.handler.can_handle("xlsx") is False
        assert self.handler.can_handle("csv") is False

    def test_basic_parse(self, temp_dir):
        path = temp_dir / "test.xls"
        data = [
            ["Name", "Age", "City"],
            ["Alice", 30, "NY"],
            ["Bob", 25, "LA"],
        ]
        _create_xls_file(path, data)

        options = ParseOptions(header_rows=1, skip_rows=0)
        df = self.handler.parse(path, "Sheet1", options)
        assert df.to_dict("list") == {
            "Name": ["Alice", "Bob"],
            "Age": [30, 25],
            "City": ["NY", "LA"],
        }

    def test_skip_rows(self, temp_dir):
        path = temp_dir / "test.xls"
        # Row 0: metadata, Row 1: header, Rows 2+: data
        data = [
            ["Report Title", "", ""],
            ["Name", "Age", "City"],
            ["Alice", 30, "NY"],
            ["Bob", 25, "LA"],
        ]
        _create_xls_file(path, data)

        options = ParseOptions(header_rows=1, skip_rows=1)
        df = self.handler.parse(path, "Sheet1", options)
        assert df.to_dict("list") == {
            "Name": ["Alice", "Bob"],
            "Age": [30, 25],
            "City": ["NY", "LA"],
        }

    def test_skip_footer(self, temp_dir):
        path = temp_dir / "test.xls"
        data = [
            ["Name", "Value"],
            ["A", 10],
            ["B", 20],
            ["Total", 30],
        ]
        _create_xls_file(path, data)

        options = ParseOptions(header_rows=1, skip_footer=1)
        df = self.handler.parse(path, "Sheet1", options)
        assert df.to_dict("list") == {"Name": ["A", "B"], "Value": [10, 20]}

    def test_max_rows(self, temp_dir):
        path = temp_dir / "test.xls"
        data = [
            ["Name", "Value"],
            ["A", 1],
            ["B", 2],
            ["C", 3],
            ["D", 4],
        ]
        _create_xls_file(path, data)

        options = ParseOptions(header_rows=1, max_rows=2)
        df = self.handler.parse(path, "Sheet1", options)
        assert df.to_dict("list") == {"Name": ["A", "B"], "Value": [1, 2]}

    def test_header_rows_zero(self, temp_dir):
        path = temp_dir / "test.xls"
        data = [
            ["A", 1],
            ["B", 2],
        ]
        _create_xls_file(path, data)

        options = ParseOptions(header_rows=0)
        df = self.handler.parse(path, "Sheet1", options)
        assert df.to_dict("list") == {"col_0": ["A", "B"], "col_1": [1, 2]}

    def test_multi_row_headers(self, temp_dir):
        path = temp_dir / "test.xls"
        data = [
            ["Category", "Sales", "Sales"],
            ["", "Q1", "Q2"],
            ["Product A", 100, 200],
            ["Product B", 300, 400],
        ]
        _create_xls_file(path, data)

        options = ParseOptions(header_rows=2)
        df = self.handler.parse(path, "Sheet1", options)
        assert df.to_dict("list") == {
            "Category": ["Product A", "Product B"],
            "Sales__Q1": [100, 300],
            "Sales__Q2": [200, 400],
        }

    @pytest.mark.parametrize(("header_rows", "skip_footer"), [(3, 0), (2, 1)])
    def test_insufficient_headers_raise_format_error(self, temp_dir, header_rows, skip_footer):
        path = temp_dir / "short.xls"
        _create_xls_file(path, [["Name", "Year"], ["A", 2025]])
        with pytest.raises(FormatError) as caught:
            self.handler.parse(
                path, None, ParseOptions(header_rows=header_rows, skip_footer=skip_footer)
            )
        assert caught.value.context["file_path"] == str(path)

    def test_get_sheet_names(self, temp_dir):
        path = temp_dir / "test.xls"
        _create_xls_file(path, [["A"], [1]], sheet_name="MySheet")

        names = self.handler.get_sheet_names(path)
        assert names == ["MySheet"]

    def test_validate(self, temp_dir):
        path = temp_dir / "test.xls"
        _create_xls_file(path, [["A"], [1]])

        is_valid, error = self.handler.validate(path)
        assert is_valid is True
        assert error is None

    def test_file_like_object(self):
        data = [
            ["Name", "Value"],
            ["A", 1],
            ["B", 2],
        ]
        buf = _create_xls(data)
        buf.seek(6)

        options = ParseOptions(header_rows=1)
        df = self.handler.parse(buf, None, options)
        assert not buf.closed and buf.tell() == 6
        assert df.to_dict("list") == {"Name": ["A", "B"], "Value": [1, 2]}

    def test_multi_sheet_public_api(self, temp_dir):
        """Legacy XLS remains supported through the high-level multi-sheet API."""
        from messy_xlsx import read_all_sheets

        path = temp_dir / "multi_sheet.xls"
        _create_xls_file(
            path,
            [["Name", "Value"], ["A", 1], ["B", 2]],
            Other=[["Name", "Value"], ["C", 7], ["D", 8]],
        )

        sheets = read_all_sheets(path)

        assert list(sheets) == ["Sheet1", "Other"]
        assert sheets["Sheet1"].to_dict("list") == {"name": ["A", "B"], "value": [1, 2]}
        assert sheets["Other"].to_dict("list") == {"name": ["C", "D"], "value": [7, 8]}

    def test_workbook_public_api(self, temp_dir):
        """Legacy XLS parses through the primary workbook API."""
        from messy_xlsx import MessyWorkbook

        path = temp_dir / "workbook.xls"
        _create_xls_file(path, [["Name", "Value"], ["A", 1], ["B", 2]])

        with MessyWorkbook(path) as workbook:
            df = workbook.to_dataframe()

        assert df.to_dict("list") == {"name": ["A", "B"], "value": [1, 2]}
