"""Contract tests for public models, enum coercion, config bounds, exceptions, and MessySheet."""

from __future__ import annotations

import pickle

import openpyxl
import pytest

from messy_xlsx import (
    CellValue,
    CircularReferenceError,
    CircularRefStrategy,
    DataType,
    FormatInfo,
    FormatType,
    FormulaConfig,
    FormulaEvaluationMode,
    HeaderDetectionMode,
    HeaderFallback,
    MergeStrategy,
    MessyWorkbook,
    MultiSheetOptions,
    SheetConfig,
    SheetError,
    SheetInfo,
    StructureInfo,
)
from messy_xlsx.models import TableInfo
from messy_xlsx.sheet import MessyTable

pytestmark = pytest.mark.contract


class TestEnumCoercionContracts:
    """Dataclasses accept both raw strings and StrEnum members and reject invalid values."""

    @pytest.mark.parametrize(
        ("kwargs", "attr", "expected"),
        [
            ({"merge_strategy": "fill"}, "merge_strategy", MergeStrategy.FILL),
            ({"merge_strategy": MergeStrategy.SKIP}, "merge_strategy", MergeStrategy.SKIP),
            (
                {"header_detection_mode": "auto"},
                "header_detection_mode",
                HeaderDetectionMode.AUTO,
            ),
            ({"header_fallback": "none"}, "header_fallback", HeaderFallback.NONE),
        ],
    )
    def test_sheet_config_enum_coercion(self, kwargs, attr, expected):
        cfg = SheetConfig(**kwargs)
        assert getattr(cfg, attr) is expected
        assert getattr(cfg, attr) == expected.value

    @pytest.mark.parametrize(
        ("kwargs", "match"),
        [
            ({"merge_strategy": "banana"}, "banana"),
            ({"header_detection_mode": "turbo"}, "turbo"),
            ({"header_fallback": "crash"}, "crash"),
        ],
    )
    def test_sheet_config_rejects_invalid_enums(self, kwargs, match):
        with pytest.raises(ValueError, match=match):
            SheetConfig(**kwargs)

    def test_cell_value_and_format_info_enum_coercion(self):
        cell = CellValue(value=42, data_type="number")
        assert cell.data_type is DataType.NUMBER and cell.data_type == "number"
        assert CellValue(value=None).data_type is DataType.EMPTY
        with pytest.raises(ValueError):
            CellValue(value=None, data_type="nonexistent")

        info = FormatInfo(format_type="xlsx")
        assert info.format_type is FormatType.XLSX and info.format_type == "xlsx"
        assert FormatInfo(format_type=FormatType.CSV).format_type is FormatType.CSV
        with pytest.raises(ValueError):
            FormatInfo(format_type="pdf")


class TestConfigBoundsValidation:
    """Numeric bounds validation on SheetConfig and FormulaConfig."""

    @pytest.mark.parametrize(
        ("kwargs", "match"),
        [
            ({"skip_rows": -1}, "skip_rows must be >= 0"),
            ({"header_rows": -5}, "header_rows must be >= 0"),
            ({"skip_footer": -1}, "skip_footer must be >= 0"),
            ({"header_confidence_threshold": -0.1}, "header_confidence_threshold"),
            ({"header_confidence_threshold": 1.5}, "header_confidence_threshold"),
            ({"header_confidence_threshold": float("nan")}, "header_confidence_threshold"),
            ({"header_confidence_threshold": float("inf")}, "header_confidence_threshold"),
        ],
    )
    def test_sheet_config_rejects_out_of_bounds_values(self, kwargs, match):
        with pytest.raises(ValueError, match=match):
            SheetConfig(**kwargs)

    @pytest.mark.parametrize(
        "kwargs",
        [
            {},
            {"skip_rows": 0, "header_rows": 0, "skip_footer": 0},
            {"header_confidence_threshold": 0.0},
            {"header_confidence_threshold": 0.5},
            {"header_confidence_threshold": 1.0},
            {"skip_rows": 10, "header_rows": 2, "skip_footer": 3},
        ],
    )
    def test_sheet_config_accepts_valid_boundary_values(self, kwargs):
        cfg = SheetConfig(**kwargs)
        for key, value in kwargs.items():
            assert getattr(cfg, key) == value

    @pytest.mark.parametrize(
        ("kwargs", "match"),
        [
            ({"max_iterations": 0}, "max_iterations must be >= 1"),
            ({"max_iterations": -10}, "max_iterations must be >= 1"),
            ({"max_depth": 0}, "max_depth must be >= 1"),
            ({"max_depth": -1}, "max_depth must be >= 1"),
        ],
    )
    def test_formula_config_rejects_invalid_bounds(self, kwargs, match):
        with pytest.raises(ValueError, match=match):
            FormulaConfig(**kwargs)

    def test_formula_config_accepts_valid_boundaries(self):
        cfg = FormulaConfig(max_iterations=1, max_depth=1)
        assert (cfg.max_iterations, cfg.max_depth) == (1, 1)


def test_model_methods_reprs_and_exception_formatting(tmp_path):
    """Verify TableInfo, CellValue, SheetError, CircularReferenceError.__str__, and MessySheet/Table."""
    # TableInfo with and without header
    with_hdr = TableInfo(
        start_row=2, end_row=10, start_col=2, end_col=5, has_header=True, header_row=3
    )
    assert with_hdr.row_count == 7
    assert with_hdr.column_count == 4
    assert with_hdr.to_range_string() == "B2:E10"

    no_hdr = TableInfo(start_row=2, end_row=10, start_col=1, end_col=3, has_header=False)
    assert no_hdr.row_count == 9
    assert no_hdr.to_range_string() == "A2:C10"

    # CellValue repr, is_formula, is_error
    plain = CellValue(value=123, data_type=DataType.NUMBER)
    assert repr(plain) == "CellValue(123)"
    assert not plain.is_formula and not plain.is_error

    formula_cell = CellValue(value=30, formula="=A1+B1", data_type=DataType.NUMBER)
    assert repr(formula_cell) == "CellValue(30, formula='=A1+B1')"
    assert formula_cell.is_formula and not formula_cell.is_error

    assert CellValue(value="#DIV/0!", data_type=DataType.ERROR).is_error is True
    assert CellValue(value="#N/A", data_type=DataType.EMPTY).is_error is True
    assert CellValue(value="#N/A", data_type=DataType.TEXT).is_error is False

    # SheetError serialization
    err = SheetError("Sales", "FormatError", "bad xml", {"row": 5})
    assert err.to_dict() == {
        "sheet_name": "Sales",
        "error_type": "FormatError",
        "message": "bad xml",
        "context": {"row": 5},
    }

    # CircularReferenceError.__str__ with and without cycle
    with_cycle = CircularReferenceError("Circular ref", cycle=["Sheet!A1", "Sheet!B1", "Sheet!A1"])
    assert str(with_cycle) == "Circular ref: Sheet!A1 -> Sheet!B1 -> Sheet!A1"
    without_cycle = CircularReferenceError("Circular ref")
    assert str(without_cycle) == "Circular ref"

    # MessySheet.__repr__, MessyTable(TableInfo), and range/cell indexing
    path = tmp_path / "sheet_api.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Metrics"
    ws.append(["Name", "Qty"])
    ws.append(["A", 10])
    ws.append(["B", 20])
    wb.save(path)
    wb.close()

    with MessyWorkbook(path) as book:
        sheet = book.get_sheet("Metrics")
        assert repr(sheet) == "MessySheet('Metrics')"
        direct_table = MessyTable(sheet, TableInfo(1, 3, 1, 2, has_header=True, header_row=1))
        assert direct_table.row_count == 2 and direct_table.column_count == 2
        assert direct_table.to_dataframe().to_dict("list") == {"name": ["A", "B"], "qty": [10, 20]}
        grid = sheet["A1:B2"]
        assert [[c.value for c in row] for row in grid] == [["Name", "Qty"], ["A", 10]]


def test_public_dataclasses_survive_pickle_round_trip():
    """All public configuration and metadata dataclasses are picklable for multiprocessing workers."""
    objects = [
        SheetConfig(
            skip_rows=2, merge_strategy=MergeStrategy.FIRST_ONLY, type_hints={"id": "TEXT"}
        ),
        FormulaConfig(
            mode=FormulaEvaluationMode.CACHED_ONLY,
            circular_strategy=CircularRefStrategy.RETURN_CACHED,
        ),
        StructureInfo(1, 10, 1, 3, 1, 1, 0.95),
        TableInfo(1, 10, 1, 3),
        FormatInfo(FormatType.XLSX, 0.95, "Office Open XML", is_compressed=True),
        CellValue(42, formula="=A1*2", data_type=DataType.NUMBER),
        SheetError("Sheet1", "StructureError", "bad header", {"phase": "header"}),
        SheetInfo("Sheet1", 10, 3, 0, False, False, None, header_rows=1),
        MultiSheetOptions(sheets=["Sheet1"], min_rows=2, type_hints={"id": "TEXT"}),
    ]
    for obj in objects:
        assert pickle.loads(pickle.dumps(obj)) == obj
