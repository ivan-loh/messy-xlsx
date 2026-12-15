"""Multi-sheet Excel parser with auto-detection and cleaning."""

# ============================================================================
# Imports
# ============================================================================

from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Any

import pandas as pd

from messy_xlsx.detection.format_detector import is_delimited_table
from messy_xlsx.detection.header_detector import detect_header_row, looks_like_pivot
from messy_xlsx.exceptions import FormatError, StructureError
from messy_xlsx.models import SheetConfig
from messy_xlsx.parsing import CSVHandler, FormatHandler, ParseOptions, XLSHandler, XLSXHandler
from messy_xlsx.utils import unique_column_names

if TYPE_CHECKING:
    from messy_xlsx.workbook import MessyWorkbook


@dataclass
class SheetInfo:
    """Information about a sheet's structure."""

    name: str
    row_count: int
    col_count: int
    header_row: int  # 0-indexed row where headers are
    is_empty: bool = False
    is_pivot: bool = False
    skip_reason: str | None = None

    @property
    def column_count(self) -> int:
        """Number of columns (descriptive alias for ``col_count``)."""
        return self.col_count


@dataclass
class MultiSheetOptions:
    """Options for multi-sheet parsing."""

    # Which sheets to parse (None = auto-detect data sheets)
    sheets: list[str] | None = None

    # Skip sheets that look like pivot tables
    skip_pivots: bool = True

    # Skip empty sheets
    skip_empty: bool = True

    # Minimum rows to consider a sheet as "data"
    min_rows: int = 2

    # Minimum columns to consider a sheet as "data"
    min_cols: int = 1

    # Maximum rows to scan for header detection
    header_scan_rows: int = 10

    # Clean column names for BigQuery/database compatibility
    clean_column_names: bool = True

    # Ensure type consistency (no mixed str/float columns)
    ensure_type_consistency: bool = True

    # Missing value handling options
    use_extended_missing_list: bool = False
    preserve_types: bool = True

    # Number normalization
    normalize_numbers: bool = True
    decimal_separator: str | None = None
    thousands_separator: str | None = None

    # Custom sheet filter function
    sheet_filter: Callable[[SheetInfo], bool] | None = None

    # Independent switches for consumers that normalize their own text.
    normalize_dates: bool = True
    normalize_whitespace: bool = True


# ============================================================================
# Core
# ============================================================================


class _LegacyRawHandler:
    """Compatibility for 0.9 upload previews that sanitize the raw headers again."""

    def __init__(self, reader: FormatHandler):
        self.reader = reader

    def parse(self, file_source: str | Path, sheet: str, options: ParseOptions) -> pd.DataFrame:
        frame = self.reader.parse(Path(file_source), sheet, options)
        # A simple per-name counter creates duplicate keys for A, A_1, A.
        # Resolve collisions before downstream code matches raw and clean columns.
        frame.columns = unique_column_names(frame.columns, preserve_labels=True)
        return frame


class MultiSheetParser:
    """
    Parse multiple sheets from an Excel file with auto-detection.

    Handles:
    - Automatic header row detection (skips metadata rows)
    - Empty sheet filtering
    - Pivot table detection
    - Type consistency (no mixed str/float columns)
    - Column name cleaning for BigQuery compatibility
    """

    def __init__(self, file_path: str | Path, options: MultiSheetOptions | None = None):
        """
        Initialize parser.

        Args:
            file_path: Path to Excel file
            options: Parsing options
        """
        self.file_path = Path(file_path)
        self.options = options or MultiSheetOptions()

        # Multi-sheet parsing is intentionally limited to Excel workbooks.
        ext = self.file_path.suffix.lower()
        if ext not in (".xlsx", ".xlsm", ".xls"):
            raise ValueError(f"Unsupported file type: {ext}")

        # Older callers read the raw frame via parser._handler.parse(...).
        # Keep that access available alongside the public read_raw_sheet API.
        self._reader: FormatHandler = XLSHandler() if ext == ".xls" else XLSXHandler()
        if self.file_path.is_file() and is_delimited_table(self.file_path):
            self._reader = CSVHandler()
        self._handler = _LegacyRawHandler(self._reader)

    def read_raw_sheet(self, sheet_name: str, *, header_row: int = 0) -> pd.DataFrame:
        """Read one sheet without normalization or column name sanitization.

        Pass the zero-based header_row from analyze_sheets() to skip report
        banners. Empty rows and columns inside the data are retained.
        """
        if header_row < 0:
            raise ValueError("header_row must be nonnegative")
        return self._reader.parse(
            self.file_path, sheet_name, ParseOptions(skip_rows=header_row, header_rows=1)
        )

    def analyze_sheets(self) -> list[SheetInfo]:
        """
        Analyze all sheets and return their structure info.

        Returns:
            List of SheetInfo objects describing each sheet
        """
        from messy_xlsx.workbook import MessyWorkbook

        with MessyWorkbook(self.file_path) as workbook:
            return [self._analyze_sheet(workbook, name) for name in workbook.sheet_names]

    def parse_all(self) -> dict[str, pd.DataFrame]:
        """
        Parse all data sheets and return cleaned DataFrames.

        Returns:
            Dict mapping sheet name to cleaned DataFrame
        """
        from messy_xlsx.workbook import MessyWorkbook

        results = {}
        with MessyWorkbook(self.file_path) as workbook:
            selected = set(self.options.sheets or ())
            for name in workbook.sheet_names:
                if selected and name not in selected:
                    continue
                with workbook._share_worksheet(name, enabled=self.options.sheet_filter is None):
                    info = self._analyze_sheet(workbook, name)
                    if info.skip_reason:
                        continue
                    if self.options.sheet_filter and not self.options.sheet_filter(info):
                        continue

                    df = self._parse_sheet(workbook, info)
                    if not df.empty:
                        results[info.name] = df

        return results

    def parse_sheet(self, sheet_name: str) -> pd.DataFrame:
        """
        Parse a specific sheet.

        Args:
            sheet_name: Name of sheet to parse

        Returns:
            Cleaned DataFrame
        """
        from messy_xlsx.workbook import MessyWorkbook

        with MessyWorkbook(self.file_path) as workbook, workbook._share_worksheet(sheet_name):
            info = self._analyze_sheet(workbook, sheet_name)
            return self._parse_sheet(workbook, info)

    def _analyze_sheet(self, workbook: "MessyWorkbook", sheet_name: str) -> SheetInfo:
        """Compute filter metadata without materializing a second XLSX DataFrame."""
        first_row = 0
        if workbook.format_type in ("xls", "csv", "tsv"):
            try:
                raw = workbook.to_dataframe(
                    sheet_name,
                    config=SheetConfig(
                        auto_detect=False,
                        header_rows=0,
                        normalize=False,
                        sanitize_column_names=False,
                    ),
                )
            except FormatError as exc:
                return SheetInfo(
                    sheet_name, 0, 0, 0, is_empty=True, skip_reason=f"Parse error: {exc}"
                )
            rows, cols = raw.shape
            is_pivot = looks_like_pivot(raw.head(20).to_numpy().flat)
            header_row = detect_header_row(raw, self.options.header_scan_rows)
            if header_row and header_row == rows - 1:
                header_row = 0
        else:
            try:
                structure = workbook.get_structure(sheet_name)
            except StructureError as exc:
                return SheetInfo(
                    sheet_name, 0, 0, 0, is_empty=True, skip_reason=f"Parse error: {exc}"
                )
            # Rows include preamble/offset rows so the header remains an
            # absolute worksheet offset. Columns span the used range.
            rows = 0 if structure.is_empty else structure.data_end_row
            cols = (
                0 if structure.is_empty else structure.data_end_col - structure.data_start_col + 1
            )
            if rows and structure.merged_ranges:
                # Merge fill can extend the last physical data cell. Report
                # the same row coordinates that the bulk reader materializes.
                rows = max(rows, max(bounds[2] for bounds in structure.merged_ranges))
            is_pivot = structure.is_pivot
            first_row = max(0, structure.data_start_row - 1)
            header_row = max(0, (structure.header_row or 1) - 1)
            if cols == 1:
                # With no neighbouring labels a later text value is weak
                # evidence for discarding the start of a one-column list.
                header_row = first_row

        # Excluding a tab from bulk results must not erase its coordinates.
        # Explicit reads and preview clients still consume this information.
        # A known header after pure blank padding needs no preamble scan.
        # Without header evidence preserve that first populated row as data.
        if header_row >= self.options.header_scan_rows and header_row != first_row:
            header_row = 0
        if (
            not cols
            or rows <= header_row + 1
            or rows < self.options.min_rows
            or cols < self.options.min_cols
        ):
            reason = "Empty sheet" if not rows or not cols else "Too small"
            return SheetInfo(
                sheet_name,
                rows,
                cols,
                header_row,
                is_empty=True,
                is_pivot=is_pivot,
                skip_reason=reason if self.options.skip_empty else None,
            )

        if is_pivot and self.options.skip_pivots:
            return SheetInfo(
                sheet_name, rows, cols, header_row, is_pivot=True, skip_reason="Pivot table"
            )

        return SheetInfo(sheet_name, rows, cols, header_row, is_pivot=is_pivot)

    def _parse_sheet(self, workbook: "MessyWorkbook", info: SheetInfo) -> pd.DataFrame:
        """Parse and clean a single sheet."""
        config = SheetConfig(
            auto_detect=False,
            skip_rows=info.header_row,
            header_rows=1,
            include_hidden=True,
            sanitize_column_names=self.options.clean_column_names,
            normalize_numbers=self.options.normalize_numbers,
            normalize_dates=self.options.normalize_dates,
            normalize_whitespace=self.options.normalize_whitespace,
            use_extended_missing_list=self.options.use_extended_missing_list,
            preserve_types=self.options.preserve_types,
            ensure_type_consistency=self.options.ensure_type_consistency,
            decimal_separator=self.options.decimal_separator,
            thousands_separator=self.options.thousands_separator,
        )
        return workbook.to_dataframe(info.name, config=config)


# ============================================================================
# Convenience Functions
# ============================================================================


def read_all_sheets(
    file_path: str | Path,
    **options_kwargs: Any,
) -> dict[str, pd.DataFrame]:
    """
    Read all data sheets from an Excel file.

    Automatically:
    - Skips empty sheets and pivot tables
    - Detects header rows (skips metadata)
    - Cleans column names for BigQuery/databases
    - Ensures type consistency per column

    Args:
        file_path: Path to Excel file
        **options_kwargs: Options passed to MultiSheetOptions

    Returns:
        Dict mapping sheet name to cleaned DataFrame

    Example:
        >>> sheets = read_all_sheets("messy_file.xlsx")
        >>> for name, df in sheets.items():
        ...     print(f"{name}: {len(df)} rows")
    """
    options = MultiSheetOptions(**options_kwargs)
    parser = MultiSheetParser(file_path, options)
    return parser.parse_all()


def analyze_excel(file_path: str | Path) -> list[SheetInfo]:
    """
    Analyze an Excel file's structure without loading data.

    Returns:
        List of SheetInfo describing each sheet

    Example:
        >>> infos = analyze_excel("messy_file.xlsx")
        >>> for info in infos:
        ...     print(f"{info.name}: {info.row_count} rows, header at row {info.header_row}")
    """
    parser = MultiSheetParser(file_path)
    return parser.analyze_sheets()
