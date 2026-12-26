"""Tests for XLS file handler."""

import io

import pandas as pd
import pytest

from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.parsing.base_handler import ParseOptions
from messy_xlsx.parsing.xls_handler import XLSHandler

pytestmark = pytest.mark.contract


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

    def test_merged_cells_formulas_booleans_and_mixed_padded_text(self, tmp_path):
        """Pin XLS behavior for merged cells, uncached formulas, booleans, and padded text IDs."""
        xlwt = pytest.importorskip("xlwt")
        wb = xlwt.Workbook()
        ws = wb.add_sheet("Features")
        ws.write(0, 0, "Code")
        ws.write(0, 1, "Group")
        ws.write(0, 2, "Flag")
        ws.write(0, 3, "Calc")
        ws.write(1, 0, "00123")
        ws.write_merge(1, 2, 1, 1, "North")
        ws.write(1, 2, True)
        ws.write(1, 3, xlwt.Formula("1+2"))
        ws.write(2, 0, 456)
        ws.write(2, 2, False)
        path = tmp_path / "features.xls"
        wb.save(str(path))

        df = self.handler.parse(path, "Features", ParseOptions(header_rows=1))
        assert df["Code"].tolist() == ["00123", 456]
        assert df["Group"].iloc[0] == "North"
        assert pd.isna(df["Group"].iloc[1])
        assert df["Flag"].tolist() == [True, False]

    def test_corrupt_xls_missing_sheet_and_permission_errors(self, tmp_path, monkeypatch):
        """Corrupt XLS fails validate()/parse(), falls back on get_sheet_names(), and wraps PermissionError."""
        corrupt = tmp_path / "corrupt.xls"
        corrupt.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1corrupted-ole2-body")

        ok, err = self.handler.validate(corrupt)
        assert not ok and err
        with pytest.raises(FormatError):
            self.handler.parse(corrupt, "Sheet1", ParseOptions())
        assert self.handler.get_sheet_names(corrupt) == ["Sheet1"]

        valid = tmp_path / "valid.xls"
        _create_xls_file(valid, [["A"], [1]], sheet_name="RealSheet")
        with pytest.raises(FormatError):
            self.handler.parse(valid, "MissingSheet", ParseOptions())

        with monkeypatch.context() as mp:
            mp.setattr(
                self.handler,
                "_open_book",
                lambda *_a, **_kw: (_ for _ in ()).throw(PermissionError("denied")),
            )
            with pytest.raises(FileError, match="Permission denied"):
                self.handler.parse(valid, "RealSheet", ParseOptions())
            with pytest.raises(FileError, match="Permission denied"):
                self.handler.get_sheet_names(valid)

    def test_xlrd_fallback_all_cell_types_parity_and_zero_pandas4_warnings(
        self, tmp_path, monkeypatch
    ):
        """Direct xlrd fallback matches Calamine across cell types and emits zero FutureWarnings."""
        import datetime as dt
        import warnings

        xlwt = pytest.importorskip("xlwt")
        pytest.importorskip("xlrd")

        wb = xlwt.Workbook()
        ws = wb.add_sheet("Types")
        date_style = xlwt.XFStyle()
        date_style.num_format_str = "YYYY-MM-DD"
        time_style = xlwt.XFStyle()
        time_style.num_format_str = "HH:MM:SS"
        ws.write(0, 0, "Text")
        ws.write(0, 1, "Int")
        ws.write(0, 2, "Float")
        ws.write(0, 3, "Bool")
        ws.write(0, 4, "Date")
        ws.write(0, 5, "Time")
        ws.write(0, 6, "Empty")
        ws.write(0, 7, "Text")
        ws.write(1, 0, "00123")
        ws.write(1, 1, 42)
        ws.write(1, 2, 3.5)
        ws.write(1, 3, True)
        ws.write(1, 4, dt.date(2024, 6, 15), date_style)
        ws.write(1, 5, dt.time(14, 30, 0), time_style)
        ws.write(1, 7, "NA")
        ws.write(2, 0, "")
        ws.write(2, 1, 7)
        ws.write(2, 2, 1.25)
        ws.write(2, 3, False)
        ws.write(2, 4, dt.datetime(2025, 1, 2, 8, 15), date_style)
        ws.write(2, 5, dt.time(0, 5, 10), time_style)
        ws.write(2, 7, "ok")
        path = tmp_path / "all_types.xls"
        wb.save(str(path))

        native_df = self.handler.parse(path, "Types", ParseOptions(header_rows=1))

        def fail_calamine(*_args, **_kwargs):
            raise ValueError("simulated calamine open failure")

        with monkeypatch.context() as mp, warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            mp.setattr(pd, "ExcelFile", fail_calamine)
            xlrd_df = self.handler.parse(path, "Types", ParseOptions(header_rows=1))
            names = self.handler.get_sheet_names(path)
            valid, err = self.handler.validate(path)

        future_warnings = [w for w in caught if issubclass(w.category, FutureWarning)]
        assert future_warnings == []
        assert names == ["Types"]
        assert valid is True and err is None
        pd.testing.assert_frame_equal(native_df, xlrd_df, check_exact=True)

        # Empty stream with forced xlrd fallback raises FormatError (not TypeError)
        with monkeypatch.context() as mp, pytest.raises(FormatError):
            mp.setattr(pd, "ExcelFile", fail_calamine)
            self.handler.parse(io.BytesIO(b""), None, ParseOptions())
