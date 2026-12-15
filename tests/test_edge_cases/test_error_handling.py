"""Tests for error handling with formulas and Excel errors."""

import csv
import logging
import sys
from unittest.mock import Mock

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.exceptions import FileError
from messy_xlsx.formulas import FormulaConfig, FormulaEvaluationMode


class TestFormulaErrors:
    """Test handling of Excel formula errors."""

    def test_all_formula_errors(self, temp_dir):
        """Test file with all types of Excel errors."""
        file_path = temp_dir / "formula_errors.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Error Type", "Formula", "Result"])
        cases = [
            ("DIV/0", "=1/0", "#DIV/0!"),
            ("N/A", "=NA()", "#N/A"),
            ("NAME", "=UNKNOWNFUNC()", "#NAME?"),
            ("NULL", "=A1 B1", "#NULL!"),
            ("NUM", "=SQRT(-1)", "#NUM!"),
            ("REF", "=A1000000", "#REF!"),
            ("VALUE", '=1+"text"', "#VALUE!"),
        ]
        for case in cases:
            ws.append(case)
        wb.save(file_path)
        wb.close()

        config = FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)
        with MessyWorkbook(file_path, formula_config=config) as mwb:
            frame = mwb.to_dataframe(
                config=SheetConfig(normalize=False, sanitize_column_names=False)
            )
            assert frame["Error Type"].tolist() == [label for label, _, _ in cases]
            assert frame[["Formula", "Result"]].isna().all().all()
            for row, (_, expression, error) in enumerate(cases, start=2):
                cell = mwb.get_cell("Sheet", row, 2)
                assert cell.formula == expression and cell.value is None
                assert mwb.get_cell("Sheet", row, 3).value == error


class TestCircularReferences:
    """Test handling of circular formula references."""

    def test_simple_circular_reference(self, temp_dir):
        """Test circular reference A1=B1, B1=A1."""
        file_path = temp_dir / "circular.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "=B1"
        ws["B1"] = "=A1"
        wb.save(file_path)
        wb.close()

        config = FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)

        with MessyWorkbook(file_path, formula_config=config) as mwb:
            first = mwb.get_cell("Sheet", 1, 1)
            second = mwb.get_cell("Sheet", 1, 2)
            assert (first.formula, second.formula) == ("=B1", "=A1")
            assert first.value is second.value is None


class TestComplexFormulas:
    """Test complex formula scenarios."""

    def test_nested_formulas(self, temp_dir):
        """Test deeply nested formulas."""
        file_path = temp_dir / "nested.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Value", "Formula"])
        ws["A2"] = 10
        ws["B2"] = '=IF(A2>5,IF(A2>8,"High","Medium"),"Low")'
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe(config=SheetConfig(evaluate_formulas=False))
            assert df.to_dict("list") == {
                "value": [10],
                "formula": ['=IF(A2>5,IF(A2>8,"High","Medium"),"Low")'],
            }

    def test_range_formulas(self, temp_dir):
        """Keep the range expression and surrounding empty cells."""
        file_path = temp_dir / "array.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Data", "Sum"])
        ws.append([1, "=SUM(A2:A5)"])
        ws.append([2, None])
        ws.append([3, None])
        ws.append([4, None])
        wb.save(file_path)
        wb.close()

        with MessyWorkbook(file_path) as mwb:
            df = mwb.to_dataframe(config=SheetConfig(evaluate_formulas=False))
            assert df["data"].tolist() == [1, 2, 3, 4]
            assert df["sum"].iloc[0] == "=SUM(A2:A5)"
            assert df["sum"].iloc[1:].isna().all()


class TestFormulaEvaluationModes:
    """Test different formula evaluation modes."""

    def test_disabled_mode(self, temp_dir):
        """Test formula evaluation disabled."""
        file_path = temp_dir / "formulas.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B", "Sum"])
        ws.append([1, 2, "=A2+B2"])
        wb.save(file_path)
        wb.close()

        config = FormulaConfig(mode=FormulaEvaluationMode.DISABLED)

        with MessyWorkbook(file_path, formula_config=config) as mwb:
            cell = mwb.get_cell("Sheet", 2, 3)
            assert cell.value == cell.formula == "=A2+B2"

    def test_cached_only_mode(self, temp_dir):
        """Test using only cached formula values."""
        file_path = temp_dir / "cached.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Value", "Double"])
        ws["A2"] = 5
        ws["B2"] = "=A2*2"
        wb.save(file_path)
        wb.close()

        config = FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)

        with MessyWorkbook(file_path, formula_config=config) as mwb:
            cell = mwb.get_cell("Sheet", 2, 2)
            assert cell.formula == "=A2*2"
            assert cell.value is None


class TestExceptionSerialization:
    """Test to_dict() on each exception class."""

    def test_base_exception_to_dict(self):
        from messy_xlsx.exceptions import MessyXlsxError

        e = MessyXlsxError("something went wrong", context={"key": "val"})
        d = e.to_dict()
        assert d["error"] == "MessyXlsxError"
        assert d["message"] == "something went wrong"
        assert d["context"] == {"key": "val"}

    def test_file_error_to_dict(self):
        from messy_xlsx.exceptions import FileError

        e = FileError("not found", file_path="/tmp/x.xlsx", operation="open")
        d = e.to_dict()
        assert d["error"] == "FileError"
        assert d["context"]["file_path"] == "/tmp/x.xlsx"
        assert d["context"]["operation"] == "open"

    def test_format_error_to_dict(self):
        from messy_xlsx.exceptions import FormatError

        e = FormatError(
            "bad format",
            file_path="/tmp/x.xlsx",
            detected_format="csv",
            attempted_formats=["xlsx", "xls"],
        )
        d = e.to_dict()
        assert d["error"] == "FormatError"
        assert d["context"]["detected_format"] == "csv"
        assert d["context"]["attempted_formats"] == ["xlsx", "xls"]

    def test_structure_error_to_dict(self):
        from messy_xlsx.exceptions import StructureError

        e = StructureError("no header", sheet="Sheet1", detection_phase="headers")
        d = e.to_dict()
        assert d["error"] == "StructureError"
        assert d["context"]["sheet"] == "Sheet1"
        assert d["context"]["detection_phase"] == "headers"

    def test_normalization_error_to_dict(self):
        from messy_xlsx.exceptions import NormalizationError

        e = NormalizationError(
            "type mismatch",
            column="price",
            row=5,
            value="abc",
            expected_type="float",
        )
        d = e.to_dict()
        assert d["error"] == "NormalizationError"
        assert d["context"]["column"] == "price"
        assert d["context"]["row"] == 5
        assert d["context"]["expected_type"] == "float"

    def test_formula_error_to_dict(self):
        from messy_xlsx.exceptions import FormulaError

        e = FormulaError("eval failed", cell_ref="A1", formula="=1/0")
        d = e.to_dict()
        assert d["error"] == "FormulaError"
        assert d["context"]["cell_ref"] == "A1"
        assert d["context"]["formula"] == "=1/0"

    def test_circular_reference_error_to_dict(self):
        from messy_xlsx.exceptions import CircularReferenceError

        e = CircularReferenceError("cycle detected", cycle=["A1", "B1", "A1"])
        d = e.to_dict()
        assert d["error"] == "CircularReferenceError"
        assert d["context"]["cycle"] == ["A1", "B1", "A1"]

    def test_unsupported_function_error_to_dict(self):
        from messy_xlsx.exceptions import UnsupportedFunctionError

        e = UnsupportedFunctionError("WEBSERVICE", cell_ref="B2")
        d = e.to_dict()
        assert d["error"] == "UnsupportedFunctionError"
        assert d["context"]["function_name"] == "WEBSERVICE"
        assert d["context"]["cell_ref"] == "B2"

    def test_none_context_values_excluded(self):
        from messy_xlsx.exceptions import FileError

        e = FileError("error", file_path=None, operation=None)
        d = e.to_dict()
        assert "file_path" not in d["context"]
        assert "operation" not in d["context"]


class TestUnsupportedFunctions:
    """Test handling of unsupported Excel functions."""

    def test_unsupported_function_placeholder(self, temp_dir, monkeypatch):
        """Test unsupported function returns placeholder."""
        file_path = temp_dir / "unsupported.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Function", "Result"])
        ws.append(["WEBSERVICE", '=WEBSERVICE("url")'])
        wb.save(file_path)
        wb.close()

        monkeypatch.setitem(sys.modules, "xlcalculator", None)
        monkeypatch.setitem(sys.modules, "formulas", None)
        config = FormulaConfig(
            mode=FormulaEvaluationMode.CACHED_WITH_FALLBACK,
            raise_on_unsupported=False,
            unsupported_value="#UNSUPPORTED",
        )

        with MessyWorkbook(file_path, formula_config=config) as mwb:
            cell = mwb.get_cell("Sheet", 2, 2)
            assert cell.value == "#UNSUPPORTED"
            assert cell.formula == '=WEBSERVICE("url")'


@pytest.mark.parametrize("failure", ["load", "evaluation"])
def test_formula_failure_logs_debug_and_preserves_cache(
    tmp_path, caplog, monkeypatch, failure, set_formula_cache
):
    path = tmp_path / "formula.xlsx"
    wb = openpyxl.Workbook()
    wb.active["B2"] = "=A2*2"
    wb.save(path)
    wb.close()
    set_formula_cache(path, "B2", "A2*2", 81)

    engine = Mock(is_available=True)
    engine.evaluate.return_value = 94
    if failure == "load":
        engine.load_workbook.side_effect = OSError("model load unavailable")
    else:
        engine.evaluate.side_effect = ValueError("model evaluation unavailable")
    monkeypatch.setattr("messy_xlsx.workbook.FormulaEngine", lambda config: engine)
    config = FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE)
    with (
        caplog.at_level(logging.DEBUG, logger="messy_xlsx.workbook"),
        MessyWorkbook(path, formula_config=config) as workbook,
    ):
        cell = workbook.get_cell("Sheet", 2, 2)
    engine.load_workbook.assert_called_once_with(path)
    engine.evaluate.assert_called_once_with("Sheet", 2, 2, 81)
    assert cell.value == (94 if failure == "load" else 81)
    assert cell.formula == "=A2*2"
    assert any(
        record.levelno == logging.DEBUG and f"model {failure} unavailable" in record.getMessage()
        for record in caplog.records
    )


def test_get_cell_requires_workbook(sample_xlsx, monkeypatch):
    with MessyWorkbook(sample_xlsx) as workbook:
        monkeypatch.setattr(workbook, "_ensure_workbook", lambda: None)
        with pytest.raises(FileError, match="Workbook not loaded"):
            workbook.get_cell("Data", 1, 1)


class TestCsvMetadataDetectionLogging:
    """Test that CSV metadata detection logs on parse errors."""

    def test_malformed_csv_logs_debug_on_metadata_detect(self, temp_dir, caplog):
        """Metadata detection on malformed CSV should log debug."""
        bad_file = temp_dir / "bad.csv"
        bad_file.write_bytes(b"\x00\x01\x02\xff\xfe" * 100)

        from messy_xlsx.parsing.csv_handler import MetadataRowDetector

        detector = MetadataRowDetector()

        with caplog.at_level(logging.DEBUG, logger="messy_xlsx.parsing.csv_handler"):
            result = detector.detect_skip_rows(bad_file, "utf-8", ",")

        assert result == 0
        assert any("metadata" in msg and "utf-8" in msg for msg in caplog.messages)

    def test_malformed_text_logs_debug_on_metadata_detect(self, caplog, monkeypatch):
        """Metadata detection on malformed text should log debug."""
        from messy_xlsx.parsing.csv_handler import MetadataRowDetector

        detector = MetadataRowDetector()

        monkeypatch.setattr(csv, "reader", Mock(side_effect=csv.Error("invalid sample")))
        with caplog.at_level(logging.DEBUG, logger="messy_xlsx.parsing.csv_handler"):
            result = detector.detect_skip_rows_from_text("a,b", ",")

        assert result == 0
        assert any("invalid sample" in msg for msg in caplog.messages)


@pytest.mark.parametrize("error", [AttributeError, IndexError, TypeError])
def test_locale_detector_skips_broken_cells(caplog, error):
    from messy_xlsx.detection.locale_detector import LocaleDetector

    worksheet = Mock()
    worksheet.cell.side_effect = error("invalid cell")
    with caplog.at_level(logging.DEBUG, logger="messy_xlsx.detection.locale_detector"):
        result = LocaleDetector().detect(worksheet, {"end_row": 1, "end_col": 1})
    assert result.locale == "en_US"
    assert result.decimal_separator == "."
    assert any("invalid cell" in msg for msg in caplog.messages)


def test_sheet_names_use_openpyxl_when_calamine_fails(tmp_path, caplog, monkeypatch):
    from messy_xlsx.parsing.xlsx_handler import XLSXHandler

    path = tmp_path / "names.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "First"
    wb.create_sheet("東京")
    wb.save(path)
    wb.close()

    loader = Mock(side_effect=ValueError("invalid native metadata"))
    monkeypatch.setattr("messy_xlsx.parsing.xlsx_handler.load_calamine_workbook", loader)
    with caplog.at_level(logging.DEBUG, logger="messy_xlsx.parsing.xlsx_handler"):
        assert XLSXHandler().get_sheet_names(path) == ["First", "東京"]
    loader.assert_called_once()
    assert any("invalid native metadata" in msg for msg in caplog.messages)


def test_merge_and_visibility_metadata_are_independent(tmp_path):
    path = tmp_path / "metadata.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "ordinary"
    ws["B2"] = "merged"
    ws.merge_cells("B2:D2")
    ws.column_dimensions.group("C", "D", hidden=True)
    ws.row_dimensions[3].hidden = True
    wb.save(path)
    wb.close()

    with MessyWorkbook(path) as workbook:
        for row, col, merged, hidden in [
            (1, 1, False, False),
            (2, 2, True, False),
            (2, 4, True, True),
            (3, 1, False, True),
        ]:
            cell = workbook.get_cell("Sheet", row, col)
            assert cell.is_merged is merged
            assert cell.is_hidden is hidden
        # Metadata is optional on some worksheet objects.
        assert workbook._is_cell_merged(object(), 1, 1) is False
        assert workbook._is_cell_hidden(object(), 1, 1) is False
