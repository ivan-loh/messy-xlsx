"""Contract tests for exception serialization and graceful error recovery."""

from __future__ import annotations

import csv
from unittest.mock import Mock

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook
from messy_xlsx.exceptions import (
    CircularReferenceError,
    FileError,
    FormatError,
    FormulaError,
    MessyXlsxError,
    NormalizationError,
    StructureError,
    UnsupportedFunctionError,
)
from messy_xlsx.formulas import FormulaConfig, FormulaEvaluationMode

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    ("exc", "expected_name", "expected_context"),
    [
        (
            MessyXlsxError("something went wrong", context={"key": "val"}),
            "MessyXlsxError",
            {"key": "val"},
        ),
        (
            FileError("not found", file_path="/tmp/x.xlsx", operation="open"),
            "FileError",
            {"file_path": "/tmp/x.xlsx", "operation": "open"},
        ),
        (
            FormatError(
                "bad format",
                file_path="/tmp/x.xlsx",
                detected_format="csv",
                attempted_formats=["xlsx", "xls"],
            ),
            "FormatError",
            {
                "file_path": "/tmp/x.xlsx",
                "detected_format": "csv",
                "attempted_formats": ["xlsx", "xls"],
            },
        ),
        (
            StructureError("no header", sheet="Sheet1", detection_phase="headers"),
            "StructureError",
            {"sheet": "Sheet1", "detection_phase": "headers"},
        ),
        (
            NormalizationError(
                "type mismatch", column="price", row=5, value="abc", expected_type="float"
            ),
            "NormalizationError",
            {"column": "price", "row": 5, "value": "'abc'", "expected_type": "float"},
        ),
        (
            FormulaError("eval failed", cell_ref="A1", formula="=1/0"),
            "FormulaError",
            {"cell_ref": "A1", "formula": "=1/0"},
        ),
        (
            CircularReferenceError("cycle detected", cycle=["A1", "B1", "A1"]),
            "CircularReferenceError",
            {"cycle": ["A1", "B1", "A1"]},
        ),
        (
            UnsupportedFunctionError("WEBSERVICE", cell_ref="B2"),
            "UnsupportedFunctionError",
            {"function_name": "WEBSERVICE", "cell_ref": "B2"},
        ),
    ],
)
def test_exception_serialization_and_str_contract(exc, expected_name, expected_context):
    """Every MessyXlsxError subclass serializes structured context and renders human-readable text."""
    assert isinstance(exc, MessyXlsxError)
    payload = exc.to_dict()
    assert payload["error"] == expected_name
    assert payload["message"]
    for key, value in expected_context.items():
        assert payload["context"][key] == value
    rendered = str(exc)
    assert payload["message"] in rendered
    assert expected_context


def test_exception_excludes_none_context_fields():
    err = FileError("error", file_path=None, operation=None)
    assert err.to_dict()["context"] == {}
    assert str(err) == "error"


@pytest.mark.parametrize("failure", ["load", "evaluation"])
def test_formula_failure_preserves_cached_value(tmp_path, monkeypatch, failure, set_formula_cache):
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
    with MessyWorkbook(path, formula_config=config) as workbook:
        cell = workbook.get_cell("Sheet", 2, 2)
    engine.load_workbook.assert_called_once_with(path)
    engine.evaluate.assert_called_once_with("Sheet", 2, 2, 81)
    assert cell.value == (94 if failure == "load" else 81)
    assert cell.formula == "=A2*2"


def test_get_cell_requires_loaded_workbook(sample_xlsx, monkeypatch):
    with MessyWorkbook(sample_xlsx) as workbook:
        monkeypatch.setattr(workbook, "_ensure_workbook", lambda: None)
        with pytest.raises(FileError, match="Workbook not loaded"):
            workbook.get_cell("Data", 1, 1)


def test_csv_metadata_detector_degrades_gracefully_on_malformed_inputs(temp_dir, monkeypatch):
    from messy_xlsx.parsing.csv_handler import MetadataRowDetector

    bad_file = temp_dir / "bad.csv"
    bad_file.write_bytes(b"\x00\x01\x02\xff\xfe" * 100)
    detector = MetadataRowDetector()
    assert detector.detect_skip_rows(bad_file, "utf-8", ",") == 0

    monkeypatch.setattr(csv, "reader", Mock(side_effect=csv.Error("invalid sample")))
    assert detector.detect_skip_rows_from_text("a,b", ",") == 0


@pytest.mark.parametrize("error", [AttributeError, IndexError, TypeError])
def test_locale_detector_falls_back_to_en_us_on_broken_cells(error):
    from messy_xlsx.detection.locale_detector import LocaleDetector

    worksheet = Mock()
    worksheet.cell.side_effect = error("invalid cell")
    result = LocaleDetector().detect(worksheet, {"end_row": 1, "end_col": 1})
    assert result.locale == "en_US"
    assert result.decimal_separator == "."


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
