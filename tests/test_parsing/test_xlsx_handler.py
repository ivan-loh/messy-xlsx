"""Unit tests for XLSXHandler."""

from io import BytesIO

import openpyxl
import pandas as pd
import pytest

from messy_xlsx._source import SourceHandle
from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.parsing import ParseOptions, XLSXHandler, xlsx_handler

pytestmark = pytest.mark.contract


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

    def test_get_sheet_names_falls_back_to_openpyxl(self, sample_xlsx, monkeypatch):
        """Calamine failure falls back cleanly to openpyxl sheet inspection."""
        from python_calamine import CalamineError

        def fail_calamine(*args, **kwargs):
            raise CalamineError("forced calamine failure")

        monkeypatch.setattr(xlsx_handler, "load_calamine_workbook", fail_calamine)
        assert XLSXHandler().get_sheet_names(sample_xlsx) == ["Data"]

    def test_get_sheet_names_error_mapping(self, tmp_path, sample_xlsx, monkeypatch):
        """PermissionError maps to FileError and invalid archives map to FormatError."""
        bad = tmp_path / "broken.xlsx"
        bad.write_bytes(b"not a valid zip")
        with pytest.raises(FormatError):
            XLSXHandler().get_sheet_names(bad)

        def fail_calamine(*args, **kwargs):
            raise ValueError("skip calamine")

        def deny_openpyxl(*args, **kwargs):
            raise PermissionError("blocked")

        monkeypatch.setattr(xlsx_handler, "load_calamine_workbook", fail_calamine)
        monkeypatch.setattr(xlsx_handler, "load_workbook", deny_openpyxl)
        with pytest.raises(FileError) as caught:
            XLSXHandler().get_sheet_names(sample_xlsx)
        assert caught.value.context["operation"] == "get_sheets"

    def test_validate_file(self, sample_xlsx, tmp_path):
        """Test file validation for valid and corrupted XLSX files."""
        handler = XLSXHandler()

        is_valid, error = handler.validate(sample_xlsx)
        assert is_valid is True
        assert error is None

        corrupt = tmp_path / "corrupt.xlsx"
        corrupt.write_bytes(b"not an xlsx")
        is_valid_bad, bad_error = handler.validate(corrupt)
        assert is_valid_bad is False
        assert bad_error

    def test_openpyxl_fallback_default_sheet_missing_sheet_and_permission_error(
        self, sample_xlsx, monkeypatch
    ):
        """Openpyxl fallback resolves active sheet on None and maps errors accurately."""
        handler = XLSXHandler()
        with SourceHandle(sample_xlsx) as source:
            df = handler._parse_openpyxl(source, None, ParseOptions())
            assert df["Name"].tolist() == ["Alice", "Bob", "Charlie"]

            with pytest.raises(FormatError, match="not found"):
                handler._parse_openpyxl(source, "MissingSheet", ParseOptions())

        def deny(*args, **kwargs):
            raise PermissionError("denied")

        monkeypatch.setattr(xlsx_handler, "load_workbook", deny)
        with SourceHandle(sample_xlsx) as source, pytest.raises(FileError) as caught:
            handler._parse_openpyxl(source, "Data", ParseOptions())
        assert caught.value.context["operation"] == "open"

    @pytest.mark.parametrize("bad_range", ["not-a-range", "Z1:A1", "A10:A5", "A1:XFE1"])
    def test_invalid_cell_range_raises_format_error(self, sample_xlsx, bad_range):
        """Out-of-bounds or inverted cell ranges raise FormatError."""
        with pytest.raises(FormatError, match="Invalid cell range"):
            XLSXHandler().parse(sample_xlsx, "Data", ParseOptions(cell_range=bad_range))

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

    def test_clipped_cell_range_retains_outside_merge_anchor(self):
        """Selecting a sub-range inside a merged cell preserves the outside anchor under fill."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Merged"
        ws["A1"] = "Region"
        ws["B1"] = "Value"
        ws["A2"] = "North"
        ws["B2"] = 10
        ws["B3"] = 20
        ws["B4"] = 30
        ws.merge_cells("A2:A4")
        buf = BytesIO()
        wb.save(buf)
        wb.close()
        buf.seek(0)

        df_fill = XLSXHandler().parse(
            buf,
            "Merged",
            ParseOptions(cell_range="A3:B4", header_rows=0, merge_strategy="fill"),
        )
        assert df_fill.values.tolist() == [["North", 20], ["North", 30]]

        df_first = XLSXHandler().parse(
            buf,
            "Merged",
            ParseOptions(cell_range="A3:B4", header_rows=0, merge_strategy="first_only"),
        )
        assert df_first.iloc[:, 0].isna().all()
        assert df_first.iloc[:, 1].tolist() == [20, 30]

    def test_openpyxl_frame_preserves_exact_large_integers(self):
        """Nullable int64, >int64, and exact-floatable large ints preserve fidelity."""
        int64_val = 2**53 + 1
        huge_val = 2**63 + 7
        exact_float_int = 2**54
        rows = [
            [int64_val, huge_val, exact_float_int],
            [None, None, 1.5],
        ]
        frame = XLSXHandler._openpyxl_frame(rows, ["i64", "huge", "exact_f"], set())
        assert str(frame["i64"].dtype) == "Int64"
        assert int(frame["i64"].iloc[0]) == int64_val
        assert pd.isna(frame["i64"].iloc[1])
        assert frame["huge"].dtype == object
        assert frame["huge"].iloc[0] == huge_val
        assert pd.api.types.is_float_dtype(frame["exact_f"].dtype)
        assert frame["exact_f"].iloc[0] == float(exact_float_int)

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
