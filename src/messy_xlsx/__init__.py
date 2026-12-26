"""messy-xlsx: A Python library for parsing messy Excel files."""

# ============================================================================
# Imports
# ============================================================================

from typing import Any

import pandas as pd

from messy_xlsx._ooxml import formula_cache_counts
from messy_xlsx._source import SourceInput
from messy_xlsx._worksheet import share_workbook
from messy_xlsx.enums import (
    DataType,
    FormatType,
    HeaderDetectionMode,
    HeaderFallback,
    MergeStrategy,
)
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
from messy_xlsx.formulas.config import (
    CircularRefStrategy,
    FormulaConfig,
    FormulaEvaluationMode,
)
from messy_xlsx.models import (
    CellValue,
    FormatInfo,
    SheetConfig,
    SheetError,
    StructureInfo,
)
from messy_xlsx.multi_sheet import (
    MultiSheetOptions,
    MultiSheetParser,
    SheetInfo,
    SheetViews,
    analyze_excel,
    read_all_sheets,
)
from messy_xlsx.utils import sanitize_column_name
from messy_xlsx.workbook import MessyWorkbook

# ============================================================================
# Package Metadata
# ============================================================================

__version__ = "0.13.1"

__all__ = [
    "CellValue",
    "CircularRefStrategy",
    "CircularReferenceError",
    "DataType",
    "FileError",
    "FormatError",
    "FormatInfo",
    "FormatType",
    "FormulaConfig",
    "FormulaError",
    "FormulaEvaluationMode",
    "HeaderDetectionMode",
    "HeaderFallback",
    "MergeStrategy",
    "MessyWorkbook",
    "MessyXlsxError",
    "MultiSheetOptions",
    "MultiSheetParser",
    "NormalizationError",
    "SheetConfig",
    "SheetError",
    "SheetInfo",
    "SheetViews",
    "StructureError",
    "StructureInfo",
    "UnsupportedFunctionError",
    "analyze_excel",
    "analyze_structure",
    "formula_cache_counts",
    "read_all_sheets",
    "read_excel",
    "read_excel_tables",
    "sanitize_column_name",
]


# ============================================================================
# Convenience Functions
# ============================================================================


def read_excel(
    file_path: SourceInput, sheet: str | None = None, **config_kwargs: Any
) -> pd.DataFrame:
    """Quick function to read an Excel file to a pandas DataFrame."""
    config = SheetConfig(**config_kwargs) if config_kwargs else None
    with share_workbook(), MessyWorkbook(file_path, sheet_config=config) as wb:
        return wb.to_dataframe(sheet=sheet)


def read_excel_tables(file_path: SourceInput, sheet: str | None = None) -> list[pd.DataFrame]:
    """Read all detected tables from a sheet."""
    with share_workbook(), MessyWorkbook(file_path) as wb:
        name = sheet or wb.sheet_names[0]
        with wb._share_worksheet(name, tables=True):
            return [table.to_dataframe() for table in wb.get_sheet(name).tables]


def analyze_structure(file_path: SourceInput, sheet: str | None = None) -> StructureInfo:
    """Analyze and return structure info without loading data."""
    with share_workbook(), MessyWorkbook(file_path) as wb:
        return wb.get_structure(sheet or wb.sheet_names[0])
