"""MessyWorkbook - Main entry point for parsing Excel files."""

# ============================================================================
# Imports
# ============================================================================

import logging
import re
from collections.abc import Iterator
from contextlib import AbstractContextManager, contextmanager, nullcontext
from functools import cached_property
from pathlib import Path
from typing import Any, BinaryIO

import openpyxl
import pandas as pd

from messy_xlsx._excel_reader import load_workbook
from messy_xlsx._source import BackendSource, SourceHandle, describe_source
from messy_xlsx._worksheet import share_workbook, share_worksheet
from messy_xlsx.cache import get_structure_cache
from messy_xlsx.detection.format_detector import is_delimited_table
from messy_xlsx.detection.structure_analyzer import StructureAnalyzer
from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.formulas.config import FormulaConfig, FormulaEvaluationMode
from messy_xlsx.formulas.engine import FormulaEngine
from messy_xlsx.models import EXCEL_ERRORS, CellValue, SheetConfig, SheetError, StructureInfo
from messy_xlsx.normalization.pipeline import NormalizationPipeline
from messy_xlsx.parsing.base_handler import ParseOptions
from messy_xlsx.parsing.csv_handler import csv_text_targets
from messy_xlsx.parsing.handler_registry import HandlerRegistry
from messy_xlsx.parsing.parse_plan import (
    ParsePlan,
    compile_parse_plan,
    requires_structure_analysis,
    resolve_empty_selection,
)
from messy_xlsx.sheet import MessySheet
from messy_xlsx.utils import unique_column_names

# ============================================================================
# Core
# ============================================================================

logger = logging.getLogger(__name__)


class MessyWorkbook:
    """Main entry point for parsing Excel files."""

    def __init__(
        self,
        file_path_or_buffer: str | Path | BinaryIO,
        sheet_config: SheetConfig | None = None,
        formula_config: FormulaConfig | None = None,
        filename: str | None = None,
        registry: HandlerRegistry | None = None,
    ):
        """Open an Excel file for parsing.

        Args:
            file_path_or_buffer: Path to file, or file-like object (BytesIO, etc.)
            sheet_config: Configuration for parsing sheets
            formula_config: Configuration for formula evaluation
            filename: Optional filename hint when using file-like objects (for format detection)
            registry: Optional format-handler registry for custom parsing behavior
        """
        self._sheet_config = sheet_config or SheetConfig()
        self._formula_config = formula_config or FormulaConfig()

        self._default_registry = registry is None
        self._registry = registry if registry is not None else HandlerRegistry()
        self._analyzer = StructureAnalyzer(get_structure_cache())

        try:
            self._source_handle = SourceHandle(file_path_or_buffer, filename=filename)
        except Exception as e:
            file_desc = describe_source(file_path_or_buffer, filename)
            raise FormatError(
                f"Cannot read from file object: {e}",
                file_path=file_desc,
            ) from e
        self._sheets: dict[str, MessySheet] = {}
        self._formula_loaded = False
        self._wb: openpyxl.Workbook | None = None
        self._cached_wb: openpyxl.Workbook | None = None
        self._wb_source: BinaryIO | None = None
        self._cached_wb_source: BinaryIO | None = None

        try:
            with share_workbook(enabled=self._default_registry, initializing=True):
                self._initialize_source()
        except BaseException:
            self.close()
            raise

    @contextmanager
    def _registry_source(self) -> Iterator[SourceHandle | BackendSource]:
        """Adapt the internal handle for legacy registry subclasses."""
        accepts_handle = bool(type(self._registry).__dict__.get("_accepts_source_handle", False))
        if accepts_handle:
            yield self._source_handle
            return
        with self._source_handle.open_legacy() as source:
            yield source

    def _initialize_source(self) -> None:
        """Detect, inspect, and validate the source without taking ownership."""

        if self._source_handle.path is not None and not self._source_handle.path.exists():
            raise FileError(
                f"File not found: {self._source_handle.path}",
                file_path=str(self._source_handle.path),
            )

        with self._registry_source() as source:
            self._format_info = self._registry.detect_format(
                source,
                filename=self._source_handle.filename_hint,
            )

        if self._format_info.format_type == "unknown":
            file_desc = self._source_handle.description
            raise FormatError(
                f"Unknown file format: {file_desc}",
                file_path=str(file_desc),
            )

        if self._format_info.format_type == "xlsb":
            file_desc = self._source_handle.description
            raise FormatError(
                "XLSB (Excel Binary) format is not supported. "
                "Please convert the file to XLSX format.",
                file_path=str(file_desc),
                detected_format="xlsb",
            )

        # Validate extension matches detected format for Excel files
        # This catches files with .xlsx extension but different content
        if self._source_handle.path is not None:
            file_ext = self._source_handle.path.suffix.lower()
            excel_extensions = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"}
            # Some exporters give delimited tables an Excel suffix. Only
            # override it with repeated structural evidence, never plain prose.
            text_table = (
                self._format_info.format_type in ("csv", "tsv")
                and file_ext in excel_extensions
                and is_delimited_table(self._source_handle.path)
            )
            if (
                file_ext in excel_extensions
                and not text_table
                and self._format_info.format_type
                not in (
                    "xlsx",
                    "xlsm",
                    "xls",
                    "xltx",
                    "xltm",
                )
            ):
                raise FormatError(
                    f"File extension {file_ext} suggests Excel format, but content is {self._format_info.format_type}",
                    file_path=str(self._source_handle.path),
                    detected_format=self._format_info.format_type,
                )

        # Get sheet names and validate file is readable
        with self._registry_source() as source:
            if self._default_registry:
                self._sheet_names = self._registry.get_sheet_names(
                    source, format_type=self._format_info.format_type
                )
            else:
                # Preserve the one-argument protocol for custom registries.
                self._sheet_names = self._registry.get_sheet_names(source)

        # Validate that the file is actually readable (not just format-detected)
        # This catches corrupted files that pass format detection but can't be opened
        if self._format_info.format_type in ("xlsx", "xlsm", "xltx", "xltm", "xls"):
            with self._registry_source() as source:
                is_valid, error = self._registry.validate(
                    source,
                    self._format_info.format_type,
                )
            if not is_valid:
                file_desc = self._source_handle.description
                raise FormatError(
                    f"File appears corrupted or invalid: {error}",
                    file_path=str(file_desc),
                    detected_format=self._format_info.format_type,
                )

    @property
    def file_path(self) -> Path | None:
        """Path to the Excel file, or None if reading from buffer."""
        return self._source_handle.path

    @property
    def source(self) -> Path | BinaryIO:
        """The source file path or buffer."""
        return self._source_handle.original

    @property
    def sheet_names(self) -> list[str]:
        """List of sheet names in the workbook."""
        return self._sheet_names.copy()

    @property
    def format_type(self) -> str:
        """Detected file format (xlsx, xls, csv, etc.)."""
        return self._format_info.format_type

    def get_sheet(self, name: str | None = None) -> MessySheet:
        """Get a sheet by name."""
        if name is None:
            name = self._sheet_names[0]

        if name not in self._sheet_names:
            file_desc = self._source_handle.description
            raise FormatError(
                f"Sheet '{name}' not found",
                file_path=str(file_desc),
            )

        if name not in self._sheets:
            self._sheets[name] = MessySheet(self, name)

        return self._sheets[name]

    def to_dataframe(
        self,
        sheet: str | None = None,
        config: SheetConfig | None = None,
    ) -> pd.DataFrame:
        """Convert a sheet to a pandas DataFrame."""
        sheet_name = sheet or self._sheet_names[0]
        return self._parse_sheet(sheet_name, config)

    def to_dataframes(
        self,
        config: SheetConfig | None = None,
        include_errors: bool = False,
    ) -> dict[str, pd.DataFrame] | tuple[dict[str, pd.DataFrame], list[SheetError]]:
        """Convert all sheets to DataFrames.

        Args:
            config: Optional sheet configuration.
            include_errors: If True, return a tuple of (results, errors) instead
                of just results. Each error contains structured information about
                which sheet failed and why.

        Returns:
            If include_errors is False (default): dict mapping sheet name to DataFrame.
            If include_errors is True: tuple of (results_dict, errors_list).
        """
        result = {}
        errors: list[SheetError] = []
        with share_workbook(enabled=self._default_registry):
            for name in self._sheet_names:
                try:
                    result[name] = self._parse_sheet(name, config)
                except Exception as e:
                    logger.warning("Failed to parse sheet %r, skipping", name, exc_info=True)
                    if include_errors:
                        context = {}
                        if hasattr(e, "context"):
                            context = e.context
                        errors.append(
                            SheetError(
                                sheet_name=name,
                                error_type=type(e).__name__,
                                message=str(e),
                                context=context,
                            )
                        )
        if include_errors:
            return result, errors
        return result

    def get_structure(self, sheet: str | None = None) -> StructureInfo:
        """Get detected structure for a sheet."""
        sheet_name = sheet or self._sheet_names[0]
        return self._analyze_structure(sheet_name, self._sheet_config)

    def get_cell(
        self,
        sheet: str,
        row: int,
        col: int,
    ) -> CellValue:
        """Get a single cell value."""
        self._ensure_workbook()

        if self._wb is None:
            raise FileError("Workbook not loaded — call _ensure_workbook() first")
        ws = self._wb[sheet]
        cell = ws.cell(row, col)

        resolved_value = cell.value
        value_type = cell.data_type

        formula = None
        is_formula = False
        if hasattr(cell, "data_type") and cell.data_type == "f":
            is_formula = True
            if (
                hasattr(cell, "value")
                and isinstance(cell.value, str)
                and cell.value.startswith("=")
            ):
                formula = cell.value

        if is_formula and self._formula_config.mode != FormulaEvaluationMode.DISABLED:
            cached_cell = self._get_cached_cell(sheet, row, col)
            cached_value = cached_cell.value
            resolved_value = cached_value
            mode = self._formula_config.mode
            if mode == FormulaEvaluationMode.ALWAYS_EVALUATE or (
                mode == FormulaEvaluationMode.CACHED_WITH_FALLBACK and cached_value is None
            ):
                self._ensure_formula_engine()
                try:
                    resolved_value = self._formula_engine.evaluate(sheet, row, col, cached_value)
                except (ValueError, TypeError, KeyError) as e:
                    logger.debug(
                        "Formula evaluation failed for cell (%s, %d, %d): %s", sheet, row, col, e
                    )
            # The formula cell is always typed "f". Only the data-only view
            # records whether its saved result was an error or literal text.
            if resolved_value is cached_value:
                value_type = cached_cell.data_type

        # Identical strings can be typed errors or literal text. Preserve
        # that distinction even for strings such as "#N/A".
        if value_type == "e":
            data_type = "error"
        elif value_type in ("s", "str", "inlineStr") and isinstance(resolved_value, str):
            data_type = "text"
        else:
            data_type = self._get_data_type(resolved_value)

        is_merged = self._is_cell_merged(ws, row, col)

        is_hidden = self._is_cell_hidden(ws, row, col)

        return CellValue(
            value=resolved_value,
            formula=formula,
            is_merged=is_merged,
            is_hidden=is_hidden,
            data_type=data_type,
            original_format=cell.number_format if hasattr(cell, "number_format") else None,
        )

    def get_cell_by_ref(self, ref: str) -> CellValue:
        """Get a cell by A1-style reference."""
        from messy_xlsx.utils import cell_ref_to_coords

        sheet, row, col = cell_ref_to_coords(ref)
        sheet = sheet or self._sheet_names[0]
        return self.get_cell(sheet, row, col)

    def _parse_sheet(
        self,
        sheet: str,
        config: SheetConfig | None = None,
        *,
        detected_locale: str | None = None,
    ) -> pd.DataFrame:
        """Parse a sheet to DataFrame with normalization."""
        config = config or self._sheet_config
        format_type = self.format_type

        analyze = requires_structure_analysis(config, format_type)
        reuse = analyze and config.evaluate_formulas and not config.cell_range
        with self._share_worksheet(sheet, enabled=reuse):
            structure = self._analyze_structure(sheet, config) if analyze else None
            plan = compile_parse_plan(
                config, structure, format_type, detected_locale=detected_locale
            )
            plan, recovery = resolve_empty_selection(config, structure, plan)
            df = self._read_frame(sheet, plan)

        # Check before caller filters can intentionally empty the frame.
        if df.empty and recovery is not None:
            df = self._read_frame(sheet, recovery)

        return self._finish_frame(df, plan)

    @staticmethod
    def _finish_frame(df: pd.DataFrame, plan: ParsePlan) -> pd.DataFrame:
        # Sanitize column names if requested
        if plan.sanitize_column_names:
            df.columns = unique_column_names(df.columns)

        # Apply user renames (user overrides take precedence)
        if plan.column_renames:
            df = df.rename(columns=dict(plan.column_renames))

        # Preserve the legacy behavior where disabling normalization also
        # bypasses row filters. S15 owns any change to that public contract.
        if not plan.normalize:
            return df

        # Drop rows matching regex pattern
        if plan.drop_regex and not df.empty:
            pattern = re.compile(plan.drop_regex)
            mask = df.apply(
                lambda row: any(
                    bool(pattern.search(str(v)))
                    for v in row
                    if v is not None and not (isinstance(v, float) and pd.isna(v))
                ),
                axis=1,
            )
            df = df[~mask].reset_index(drop=True)

        # Drop rows matching column-value conditions
        if plan.drop_conditions and not df.empty:
            for col, value in plan.drop_conditions:
                if col is not None and col in df.columns:
                    df = df[df[col] != value].reset_index(drop=True)

        return df

    def _read_frame(self, sheet: str, plan: ParsePlan) -> pd.DataFrame:
        """Read and normalize one selection without applying caller filters."""
        options = plan.to_parse_options()
        raw = self._parse_frame(sheet, options)
        result = self._normalize_frame(raw, plan)

        # CSV inference happens before empty columns can be dropped. Only
        # repeat a read if that changed which surviving fields need text.
        if (
            options.csv_text_columns
            and options.infer_csv_numbers
            and options.header_rows == 1
            and len(result.columns) != len(raw.columns)
            and self.format_type in ("csv", "tsv", "txt")
        ):
            before = csv_text_targets(raw.columns.tolist(), options)
            after = csv_text_targets(result.columns.tolist(), options)
            if set(before).intersection(result.columns) != set(after):
                del raw, result
                options.csv_text_columns = after
                return self._normalize_frame(self._parse_frame(sheet, options), plan)
        return result

    def _parse_frame(self, sheet: str, options: ParseOptions) -> pd.DataFrame:
        with self._registry_source() as source:
            return self._registry.parse(
                source, sheet=sheet, options=options, format_type=self.format_type
            )

    @staticmethod
    def _normalize_frame(df: pd.DataFrame, plan: ParsePlan) -> pd.DataFrame:
        if plan.normalize:
            pipeline = NormalizationPipeline(
                decimal_separator=plan.decimal_separator,
                thousands_separator=plan.thousands_separator,
                use_extended_missing_list=plan.use_extended_missing_list,
                preserve_types=plan.preserve_types,
                infer_column_locale=plan.infer_column_locale,
            )

            df = pipeline.normalize(
                df,
                semantic_hints=dict(plan.type_hints),
                skip_steps=list(plan.skip_normalization_steps),
            )
        return df

    def _share_worksheet(
        self, sheet: str, *, enabled: bool = True, tables: bool = False
    ) -> AbstractContextManager[None]:
        if enabled and self.format_type in ("xlsx", "xlsm"):
            return share_worksheet(self._source_handle, sheet, tables=tables)
        return nullcontext()

    def _analyze_structure(self, sheet: str, config: SheetConfig | None = None) -> StructureInfo:
        """Analyze sheet structure."""
        header_patterns = config.header_patterns if config else None
        return self._analyzer.analyze(
            self._source_handle,
            sheet,
            header_patterns=header_patterns,
        )

    @cached_property
    def _formula_engine(self) -> FormulaEngine:
        """Load optional formula dependencies only for evaluation."""
        return FormulaEngine(self._formula_config)

    def _ensure_formula_engine(self) -> None:
        """Lazily load formula engine on first get_cell() call."""
        if self._formula_loaded:
            return
        self._formula_loaded = True

        if (
            self._formula_config.mode != FormulaEvaluationMode.DISABLED
            and self._formula_engine.is_available
        ):
            try:
                if self._source_handle.path is not None:
                    self._formula_engine.load_workbook(self._source_handle.path)
            except (OSError, ValueError, TypeError) as e:
                logger.debug("Formula engine load failed: %s", e)

    def _load_cell_workbook(self, *, data_only: bool) -> tuple[Any, BinaryIO | None]:
        """Load a workbook and keep any owned stream alive for cell access."""
        path = self._source_handle.path
        source: Path | BinaryIO
        owned: BinaryIO | None = None
        if path is None:
            source = owned = self._source_handle.detached_binary()
        elif path.suffix.lower() == ".xls" and self.format_type in ("xlsx", "xlsm"):
            source = owned = path.open("rb")
        else:
            source = path
        try:
            return load_workbook(source, read_only=False, data_only=data_only), owned
        except BaseException:
            if owned is not None:
                owned.close()
            raise

    def _ensure_workbook(self) -> None:
        """Ensure openpyxl workbook is loaded."""
        if self._wb is None:
            self._wb, self._wb_source = self._load_cell_workbook(data_only=False)

    def _get_cached_cell(self, sheet: str, row: int, col: int) -> Any:
        """Read a formula's cached result and type from a data-only workbook view."""
        if self._cached_wb is None:
            self._cached_wb, self._cached_wb_source = self._load_cell_workbook(data_only=True)
        return self._cached_wb[sheet].cell(row, col)

    def _get_data_type(self, value: Any) -> str:
        """Determine data type string for a value."""
        if value is None:
            return "empty"
        if isinstance(value, bool):
            return "boolean"
        if isinstance(value, (int, float)):
            return "number"
        if isinstance(value, str):
            if value in EXCEL_ERRORS:
                return "error"
            return "text"
        if hasattr(value, "date"):
            return "date"
        return "text"

    def _is_cell_merged(self, ws: Any, row: int, col: int) -> bool:
        """Check if cell is part of a merged range."""
        try:
            for merged_range in ws.merged_cells.ranges:
                if (
                    merged_range.min_row <= row <= merged_range.max_row
                    and merged_range.min_col <= col <= merged_range.max_col
                ):
                    return True
        except (AttributeError, TypeError):
            pass
        return False

    def _is_cell_hidden(self, ws: Any, row: int, col: int) -> bool:
        """Check if cell is in a hidden row or column."""
        try:
            if row in ws.row_dimensions and ws.row_dimensions[row].hidden:
                return True
            # A grouped column range has one dimension, keyed by its first column.
            for dimension in ws.column_dimensions.values():
                if dimension.hidden and dimension.min <= col <= dimension.max:
                    return True
        except (AttributeError, TypeError):
            pass
        return False

    def close(self) -> None:
        """Close the workbook and release resources."""
        workbook = self._wb
        cached_workbook = self._cached_wb
        workbook_source = getattr(self, "_wb_source", None)
        cached_workbook_source = getattr(self, "_cached_wb_source", None)
        source_handle = getattr(self, "_source_handle", None)
        self._wb = None
        self._cached_wb = None
        self._wb_source = None
        self._cached_wb_source = None

        close_error: BaseException | None = None
        if workbook is not None:
            try:
                workbook.close()
            except BaseException as error:
                close_error = error

        if cached_workbook is not None:
            try:
                cached_workbook.close()
            except BaseException as error:
                if close_error is None:
                    close_error = error
                else:
                    logger.debug(
                        "Cached workbook also failed to close",
                        exc_info=True,
                    )

        for label, owned_source in (
            ("Workbook source", workbook_source),
            ("Cached workbook source", cached_workbook_source),
        ):
            if owned_source is None:
                continue
            try:
                owned_source.close()
            except BaseException as error:
                if close_error is None:
                    close_error = error
                else:
                    logger.debug("%s also failed to close", label, exc_info=True)

        if source_handle is not None:
            try:
                source_handle.close()
            except BaseException as error:
                if close_error is None:
                    close_error = error
                else:
                    logger.debug("Source handle also failed to close", exc_info=True)

        if close_error is not None:
            raise close_error

    def __enter__(self) -> "MessyWorkbook":
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()

    def __repr__(self) -> str:
        name = (
            self._source_handle.path.name
            if self._source_handle.path is not None
            else self._source_handle.description
        )
        return f"MessyWorkbook({name!r}, sheets={self._sheet_names})"
