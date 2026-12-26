"""MessyWorkbook - Main entry point for parsing Excel files."""

# ============================================================================
# Imports
# ============================================================================

import logging
import re
from collections.abc import Iterator
from contextlib import AbstractContextManager, contextmanager, nullcontext
from functools import cached_property
from io import BytesIO
from pathlib import Path
from typing import Any, BinaryIO, Literal, overload

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from messy_xlsx._excel_reader import load_workbook
from messy_xlsx._source import (
    _OOXML_SUFFIXES,
    BackendSource,
    SourceHandle,
    SourceInput,
    describe_source,
)
from messy_xlsx._worksheet import share_workbook, share_worksheet
from messy_xlsx.cache import get_structure_cache
from messy_xlsx.detection.format_detector import is_delimited_table
from messy_xlsx.detection.structure_analyzer import StructureAnalyzer
from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.formulas.config import FormulaConfig, FormulaEvaluationMode
from messy_xlsx.formulas.engine import FormulaEngine
from messy_xlsx.models import EXCEL_ERRORS, CellValue, SheetConfig, SheetError, StructureInfo
from messy_xlsx.normalization._sample import coerce_string_view, is_text_like_dtype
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
        file_path_or_buffer: SourceInput,
        sheet_config: SheetConfig | None = None,
        formula_config: FormulaConfig | None = None,
        filename: str | None = None,
        registry: HandlerRegistry | None = None,
    ) -> None:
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
        self._closed = False
        self._formula_loaded = False
        self._wb: openpyxl.Workbook | None = None
        self._cached_wb: openpyxl.Workbook | None = None
        self._wb_source: BinaryIO | None = None
        self._cached_wb_source: BinaryIO | None = None

        try:
            with share_workbook(
                enabled=self._default_registry, initializing=True, source=self._source_handle
            ):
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

        if self._format_info.is_encrypted:
            file_desc = self._source_handle.description
            raise FormatError(
                f"File is encrypted and cannot be parsed: {file_desc}",
                file_path=str(file_desc),
                detected_format=self._format_info.format_type,
            )

        # Validate extension matches detected format for Excel files (paths and named streams)
        ext_source = self._source_handle.path or (
            Path(self._source_handle.filename_hint) if self._source_handle.filename_hint else None
        )
        if ext_source is not None:
            file_ext = ext_source.suffix.lower()
            excel_extensions = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"}
            # Some exporters give delimited tables an Excel suffix. Only
            # override it with repeated structural evidence, never plain prose.
            text_table = (
                self._format_info.format_type in ("csv", "tsv")
                and file_ext in excel_extensions
                and is_delimited_table(self._source_handle)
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
                    file_path=str(self._source_handle.description),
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

    def _ensure_open(self) -> None:
        handle = getattr(self, "_source_handle", None)
        if getattr(self, "_closed", False) or (handle is not None and handle.closed):
            raise ValueError("Workbook is closed")

    def to_dataframe(
        self,
        sheet: str | None = None,
        config: SheetConfig | None = None,
    ) -> pd.DataFrame:
        """Convert a sheet to a pandas DataFrame."""
        self._ensure_open()
        sheet_name = sheet or self._sheet_names[0]
        return self._parse_sheet(sheet_name, config)

    @overload
    def to_dataframes(
        self,
        config: SheetConfig | None = None,
        include_errors: Literal[False] = False,
    ) -> dict[str, pd.DataFrame]: ...

    @overload
    def to_dataframes(
        self,
        config: SheetConfig | None = None,
        *,
        include_errors: Literal[True],
    ) -> tuple[dict[str, pd.DataFrame], list[SheetError]]: ...

    @overload
    def to_dataframes(
        self,
        config: SheetConfig | None,
        include_errors: Literal[True],
    ) -> tuple[dict[str, pd.DataFrame], list[SheetError]]: ...

    @overload
    def to_dataframes(
        self,
        config: SheetConfig | None = None,
        include_errors: bool = False,
    ) -> dict[str, pd.DataFrame] | tuple[dict[str, pd.DataFrame], list[SheetError]]: ...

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
        self._ensure_open()
        result = {}
        errors: list[SheetError] = []
        with share_workbook(enabled=self._default_registry, source=self._source_handle):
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
        self._ensure_open()
        sheet_name = sheet or self._sheet_names[0]
        return self._analyze_structure(sheet_name, self._sheet_config)

    def get_cell(
        self,
        sheet: str,
        row: int,
        col: int,
    ) -> CellValue:
        """Get a single cell value."""
        self._ensure_open()
        self._ensure_workbook()

        if self._wb is None:
            raise FileError("Workbook not loaded — call _ensure_workbook() first")
        ws = self._wb[sheet]
        if not hasattr(ws, "cell"):
            raise FormatError(
                f"Sheet '{sheet}' is not a worksheet and has no cells",
                file_path=str(self._source_handle.description),
                detected_format=self._format_info.format_type,
            )
        cell = ws.cell(row, col)

        resolved_value = cell.value
        value_type = cell.data_type

        formula = None
        is_formula = False
        if hasattr(cell, "data_type") and cell.data_type == "f":
            is_formula = True
            if isinstance(cell.value, ArrayFormula):
                text = cell.value.text
                if isinstance(text, str) and text:
                    formula = text if text.startswith("=") else f"={text}"
                resolved_value = formula
            elif isinstance(cell.value, DataTableFormula):
                resolved_value = None
            elif (
                hasattr(cell, "value")
                and isinstance(cell.value, str)
                and cell.value.startswith("=")
            ):
                formula = cell.value
        elif getattr(ws, "array_formulae", None):
            for anchor_coord, ref in ws.array_formulae.items():
                try:
                    min_col, min_row, max_col, max_row = range_boundaries(ref)
                except ValueError:
                    continue
                if (
                    min_col is not None
                    and min_row is not None
                    and max_col is not None
                    and max_row is not None
                    and min_row <= row <= max_row
                    and min_col <= col <= max_col
                ):
                    is_formula = True
                    value_type = "f"
                    anchor_val = ws[anchor_coord].value
                    if (
                        isinstance(anchor_val, ArrayFormula)
                        and isinstance(anchor_val.text, str)
                        and anchor_val.text
                    ):
                        text = anchor_val.text
                        formula = text if text.startswith("=") else f"={text}"
                    elif isinstance(anchor_val, str) and anchor_val.startswith("="):
                        formula = anchor_val
                    resolved_value = formula
                    break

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
        self._ensure_open()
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

        # Normalize Arrow string_view columns before row-slicing filters (array_take lacks string_view kernel).
        if (plan.drop_regex or plan.drop_conditions) and not df.empty:
            for idx in range(df.shape[1]):
                series = df.iloc[:, idx]
                coerced = coerce_string_view(series)
                if coerced is not series:
                    df = df.copy(deep=False)
                    df.isetitem(idx, coerced)

        # Drop rows matching regex pattern (column-wise so ints never upcast to floats
        # and pd.NA / pd.NaT never stringify to "<NA>" / "NaT").
        if plan.drop_regex and not df.empty:
            pattern = re.compile(plan.drop_regex)
            drop_mask = np.zeros(len(df), dtype=bool)
            for idx in range(df.shape[1]):
                series = df.iloc[:, idx]
                if is_text_like_dtype(series.dtype):
                    drop_mask |= series.str.contains(pattern, na=False).to_numpy(
                        dtype=bool, na_value=False
                    )
                else:
                    valid = series.notna().to_numpy(dtype=bool, na_value=False)
                    drop_mask |= np.fromiter(
                        (
                            bool(is_valid and pattern.search(str(val)))
                            for is_valid, val in zip(valid, series, strict=True)
                        ),
                        dtype=bool,
                        count=len(df),
                    )
            if drop_mask.any():
                df = df.loc[~drop_mask].reset_index(drop=True)

        # Drop rows matching column-value conditions without dropping pd.NA / pd.NaT rows.
        if plan.drop_conditions and not df.empty:
            for col, value in plan.drop_conditions:
                if col is not None and col in df.columns:
                    target = df[col]
                    matched = (target == value).fillna(False)
                    drop_series = (
                        matched.any(axis=1) if isinstance(matched, pd.DataFrame) else matched
                    )
                    mask = drop_series.to_numpy(dtype=bool, na_value=False)
                    if mask.any():
                        df = df.loc[~mask].reset_index(drop=True)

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
        self._ensure_open()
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
                else:
                    self._formula_engine.load_workbook(BytesIO(self._source_handle.read_bytes()))
            except (OSError, ValueError, TypeError) as e:
                logger.debug("Formula engine load failed: %s", e)

    def _load_cell_workbook(self, *, data_only: bool) -> tuple[Any, BinaryIO | None]:
        """Load a workbook and keep any owned stream alive for cell access."""
        self._ensure_open()
        path = self._source_handle.path
        source: Path | BinaryIO
        owned: BinaryIO | None = None
        if path is None:
            source = owned = self._source_handle.detached_binary()
        elif path.suffix.lower() not in _OOXML_SUFFIXES and self.format_type in ("xlsx", "xlsm"):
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
        self._ensure_open()
        if self._wb is None:
            self._wb, self._wb_source = self._load_cell_workbook(data_only=False)

    def _get_cached_cell(self, sheet: str, row: int, col: int) -> Any:
        """Read a formula's cached result and type from a data-only workbook view."""
        self._ensure_open()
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
        self._closed = True
        workbook = self._wb
        cached_workbook = self._cached_wb
        workbook_source = getattr(self, "_wb_source", None)
        cached_workbook_source = getattr(self, "_cached_wb_source", None)
        source_handle = getattr(self, "_source_handle", None)
        self._wb = None
        self._cached_wb = None
        self._wb_source = None
        self._cached_wb_source = None
        self._formula_loaded = False
        formula_engine = self.__dict__.pop("_formula_engine", None)

        close_error: BaseException | None = None
        if formula_engine is not None:
            try:
                formula_engine.close()
            except BaseException as error:
                close_error = error

        if workbook is not None:
            try:
                workbook.close()
            except BaseException as error:
                if close_error is None:
                    close_error = error
                else:
                    logger.debug("Workbook also failed to close", exc_info=True)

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
        self._ensure_open()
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
