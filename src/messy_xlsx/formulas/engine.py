"""Formula evaluation engine backed by the optional ``formulas`` library."""

# ============================================================================
# Imports
# ============================================================================

from __future__ import annotations

import logging
import os
from collections.abc import Callable
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl.utils import (
    column_index_from_string,
    coordinate_to_tuple,
    get_column_letter,
    range_boundaries,
)

from messy_xlsx._excel_reader import WorkbookReader
from messy_xlsx._source import SourceInput
from messy_xlsx.exceptions import (
    CircularReferenceError,
    FormulaError,
    UnsupportedFunctionError,
)
from messy_xlsx.formulas.config import (
    CircularRefStrategy,
    FormulaConfig,
    FormulaEvaluationMode,
)

# ============================================================================
# Config
# ============================================================================

log = logging.getLogger(__name__)
_INTERNAL_FILENAME = "__messy_xlsx_internal__.xlsx"
_INTERNAL_BOOK_UPPER = _INTERNAL_FILENAME.upper()


# ============================================================================
# Helpers
# ============================================================================


class _FormulaWorkbookReader(WorkbookReader):
    """Load OOXML workbooks with security guards and Excel serial dates intact."""

    def read_worksheets(self) -> None:
        self.wb._date_formats = set()
        super().read_worksheets()


def _read_source_bytes(source: SourceInput) -> bytes:
    """Read raw OOXML bytes from a path or binary stream without moving stream cursors."""
    if isinstance(source, (str, Path, os.PathLike)):
        return Path(source).read_bytes()
    pos = source.tell()
    try:
        source.seek(0)
        return source.read()
    finally:
        source.seek(pos)


def _unwrap_formula_value(
    value: Any,
    *,
    empty_token: Any,
    token_cls: Any,
    xl_error_cls: Any,
    ranges_cls: Any,
) -> Any:
    """Convert ``formulas``/``schedula``/``numpy`` values into native Python scalars."""
    while True:
        if isinstance(value, ranges_cls):
            value = value.value
            continue
        if hasattr(value, "shape") and hasattr(value, "size") and value.size == 1:
            inner = value.flat[0] if value.shape else value.item()
            if inner is value:
                break
            value = inner
            continue
        break
    if isinstance(value, xl_error_cls):
        return str(value)
    if value is empty_token or isinstance(value, token_cls):
        return None
    if hasattr(value, "item") and not isinstance(value, (bytes, bytearray, str)):
        try:
            return value.item()
        except (ValueError, TypeError):
            return value
    return value


def _wrap_custom_function(func: Callable[..., Any], *, ranges_cls: Any) -> Callable[..., Any]:
    """Unwrap 1x1 ``Ranges`` and NumPy scalars before invoking user functions."""

    def wrapped(*args: Any) -> Any:
        unwrapped: list[Any] = []
        for arg in args:
            val = arg.value if isinstance(arg, ranges_cls) else arg
            if hasattr(val, "shape") and val.shape and hasattr(val, "size") and val.size == 1:
                val = val.flat[0]
            if hasattr(val, "item") and not isinstance(val, (bytes, bytearray, str)):
                try:
                    val = val.item()
                except (ValueError, TypeError):
                    pass
            unwrapped.append(val)
        return func(*unwrapped)

    return wrapped


def _array_follower_coords(worksheet: Any) -> set[tuple[int, int]]:
    """Return non-anchor (row, col) coordinates covered by worksheet ArrayFormula ranges."""
    followers: set[tuple[int, int]] = set()
    for anchor_coord, ref in (getattr(worksheet, "array_formulae", None) or {}).items():
        try:
            anchor_pos = coordinate_to_tuple(anchor_coord.upper())
            min_col, min_row, max_col, max_row = range_boundaries(ref)
        except ValueError:
            continue
        if None in (min_col, min_row, max_col, max_row):
            continue
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if (r, c) != anchor_pos:
                    followers.add((r, c))
    return followers


def _push_worksheet_cells(model: Any, worksheet: Any, ctx: dict[str, Any], sh_mod: Any) -> None:
    """Compile and add each cell independently so one unsupported cell never aborts loading."""
    ws, sctx = model.add_sheet(worksheet, ctx)
    references = model.references
    formula_references = model.formula_references(sctx)
    formula_ranges = model.formula_ranges(sctx)
    followers = _array_follower_coords(ws)
    eval_ctx = {"external_links": model.external_links(sctx), **sctx}
    for row in ws.iter_rows():
        for cell in row:
            if not hasattr(cell, "value") or cell.value is None:
                continue
            if (cell.row, cell.column) in followers:
                continue
            try:
                compiled = model.compile_cell(cell, eval_ctx, references, formula_references)
                model.add_cell(sh_mod.await_result(compiled), eval_ctx, formula_ranges)
            except Exception as exc:
                log.debug("Skipping uncompilable cell %s!%s: %s", ws.title, cell.coordinate, exc)


def _bind_blocked_references(
    model: Any,
    valid_sheets: set[str],
    *,
    sh_mod: Any,
    ranges_cls: Any,
    cell_cls: Any,
) -> None:
    """Bind external workbook links and missing-sheet references to ``#REF!``."""
    unresolved = [
        node
        for node in list(model.dsp.data_nodes)
        if node not in model.cells and node not in model.references
    ]
    for node_id in unresolved:
        if isinstance(node_id, sh_mod.Token):
            continue
        try:
            parsed = ranges_cls.get_range(node_id, raise_anchor=False)
        except Exception:
            continue
        if not parsed:
            continue
        filename = (parsed.get("filename") or "").upper()
        sheet_name = (parsed.get("sheet") or "").upper()
        is_external = bool(
            parsed.get("excel_id")
            or parsed.get("directory")
            or (filename and filename != _INTERNAL_BOOK_UPPER)
        )
        missing_sheet = bool(sheet_name and sheet_name not in valid_sheets)
        if is_external or missing_sheet:
            cell_cls(node_id, "=#REF!").compile().add(model.dsp)


def _expand_cycle_keys(parsed: dict[str, Any]) -> list[tuple[str, str]]:
    """Expand a single-cell or array-range parsed node into `(SHEET_UPPER, CELL_UPPER)` keys."""
    sheet = parsed["sheet"].upper()
    r1, r2, c1, c2 = parsed.get("r1"), parsed.get("r2"), parsed.get("c1"), parsed.get("c2")
    if r1 and r2 and c1 and c2 and (r1 != r2 or c1 != c2):
        min_r, max_r = int(r1), int(r2)
        min_c = column_index_from_string(c1.upper())
        max_c = column_index_from_string(c2.upper())
        if (max_r - min_r + 1) * (max_c - min_c + 1) <= 10_000:
            return [
                (sheet, f"{get_column_letter(c)}{r}")
                for r in range(min_r, max_r + 1)
                for c in range(min_c, max_c + 1)
            ]
    return [(sheet, parsed["ref"].upper())]


def _extract_circular_cells(
    model: Any,
    *,
    inv_ranges_cls: Any,
    simple_cycles_fn: Any,
    ranges_cls: Any,
) -> dict[tuple[str, str], list[str]]:
    """Map every cyclic cell `(SHEET_UPPER, CELL_UPPER)` to its human-readable cycle."""
    skip_nodes = {
        key
        for key, node in model.dsp.function_nodes.items()
        if isinstance(node["function"], inv_ranges_cls)
    }
    circular: dict[tuple[str, str], list[str]] = {}
    for cycle in simple_cycles_fn(model.dsp.dmap.succ, skip_nodes=skip_nodes):
        refs: list[tuple[str, str]] = []
        expanded_keys: list[tuple[str, str]] = []
        for node in cycle:
            if not isinstance(node, str) or node.startswith("="):
                continue
            try:
                parsed = ranges_cls.get_range(node, raise_anchor=False)
            except Exception:
                continue
            if not parsed or not parsed.get("sheet") or not parsed.get("ref"):
                continue
            filename = (parsed.get("filename") or "").upper()
            if filename and filename != _INTERNAL_BOOK_UPPER:
                continue
            refs.append((parsed["sheet"].upper(), parsed["ref"].upper()))
            expanded_keys.extend(_expand_cycle_keys(parsed))
        if not refs:
            continue
        chain = [f"{sheet}!{ref}" for sheet, ref in refs]
        chain.append(chain[0])
        for key in expanded_keys:
            circular.setdefault(key, chain)
    return circular


def _index_solution(
    solution: Any,
    *,
    sh_mod: Any,
    ranges_cls: Any,
    formula_outputs: set[str],
) -> tuple[dict[tuple[str, str], Any], dict[str, list[tuple[int, int, int, int, Any]]]]:
    """Index single-cell and array-formula range outputs from a ``formulas`` ``Solution``."""
    cells: dict[tuple[str, str], Any] = {}
    ranges: dict[str, list[tuple[int, int, int, int, Any]]] = {}
    for key, val in solution.items():
        if isinstance(key, sh_mod.Token) or not isinstance(key, str):
            continue
        try:
            parsed = ranges_cls.get_range(key, raise_anchor=False)
        except Exception:
            continue
        if not parsed:
            continue
        filename = (parsed.get("filename") or "").upper()
        sheet = (parsed.get("sheet") or "").upper()
        if not sheet or (filename and filename != _INTERNAL_BOOK_UPPER):
            continue
        r1, r2, c1, c2 = parsed.get("r1"), parsed.get("r2"), parsed.get("c1"), parsed.get("c2")
        if r1 and r2 and c1 and c2 and key in formula_outputs:
            if r1 == r2 and c1 == c2:
                cells[(sheet, f"{c1}{r1}".upper())] = val
            else:
                bounds = (
                    int(r1),
                    column_index_from_string(c1.upper()),
                    int(r2),
                    column_index_from_string(c2.upper()),
                )
                ranges.setdefault(sheet, []).append((*bounds, val))
    return cells, ranges


# ============================================================================
# Core
# ============================================================================


class FormulaEngine:
    """Formula evaluation engine backed by the optional ``formulas`` library."""

    def __init__(self, config: FormulaConfig | None = None):
        """Initialize engine."""
        self.config = config or FormulaConfig()
        self._cache: dict[str, Any] = {}
        self._eval_stack: list[str] = []
        self._custom_functions: dict[str, Callable[..., Any]] = {}

        self._init_formulas()

        self._formulas_model: Any = None
        self._formulas_solution: Any = None
        self._cell_solutions: dict[tuple[str, str], Any] = {}
        self._range_solutions: dict[str, list[tuple[int, int, int, int, Any]]] = {}
        self._circular_cells: dict[tuple[str, str], list[str]] = {}
        self._current_file: Path | None = None

    def _init_formulas(self) -> None:
        """Try to initialize the optional ``formulas`` library."""
        try:
            import formulas

            self.formulas_available = True
            self._formulas: Any = formulas
            log.debug("formulas library available")
        except ImportError:
            self.formulas_available = False
            self._formulas = None
            log.debug("formulas library not installed")

    @property
    def is_available(self) -> bool:
        """Check if the optional formula evaluation library is available."""
        return self.formulas_available

    def load_workbook(self, file_path: SourceInput) -> None:
        """Load a workbook from a path or binary stream for formula evaluation."""
        resolved: Path | None = (
            Path(file_path) if isinstance(file_path, (str, Path, os.PathLike)) else None
        )

        if resolved is not None and self._current_file == resolved:
            return

        self._current_file = resolved
        self.clear_cache()
        self._formulas_model = None
        self._circular_cells = {}

        if not self.formulas_available:
            return

        try:
            self._formulas_model, self._circular_cells = self._load_model(file_path)
            log.debug("Loaded %s with formulas library", resolved or "<stream>")
        except Exception as exc:
            log.warning("formulas library failed to load %s: %s", resolved or "<stream>", exc)
            self._formulas_model = None
            self._circular_cells = {}

    def _load_model(self, source: SourceInput) -> tuple[Any, dict[tuple[str, str], list[str]]]:
        """Build an isolated, external-link-free ``ExcelModel`` in memory."""
        import schedula as sh
        from formulas.excel import BOOK, Cell, InvRangesAssembler, Ranges
        from formulas.excel.cycle import simple_cycles

        raw_bytes = _read_source_bytes(source)
        buffer = BytesIO(raw_bytes)
        reader: _FormulaWorkbookReader | None = None
        loaded: Any = None
        try:
            reader = _FormulaWorkbookReader(
                buffer, read_only=False, data_only=False, keep_links=False
            )
            reader.read()
            loaded = reader.wb
            model = self._formulas.ExcelModel()
            model.books[_INTERNAL_BOOK_UPPER] = {BOOK: loaded}
            book, ctx = model.add_book(
                context={
                    "directory": "",
                    "filename": _INTERNAL_FILENAME,
                    "excel": _INTERNAL_BOOK_UPPER,
                }
            )
            valid_sheets = {sheet.title.upper() for sheet in book.worksheets}
            for worksheet in book.worksheets:
                _push_worksheet_cells(model, worksheet, ctx, sh)
            _bind_blocked_references(
                model, valid_sheets, sh_mod=sh, ranges_cls=Ranges, cell_cls=Cell
            )
            model.anchors()
            model.assemble()
            # Detect cycles BEFORE inverse_references(), which injects synthetic
            # bidirectional sh.bypass edges for DefinedName references.
            circular = _extract_circular_cells(
                model,
                inv_ranges_cls=InvRangesAssembler,
                simple_cycles_fn=simple_cycles,
                ranges_cls=Ranges,
            )
            model.inverse_references()
            model.books[_INTERNAL_BOOK_UPPER].pop(BOOK, None)
            return model, circular
        finally:
            if loaded is not None:
                loaded.close()
            if reader is not None and getattr(reader, "archive", None) is not None:
                reader.archive.close()
            buffer.close()

    def evaluate(
        self,
        sheet: str,
        row: int,
        col: int,
        cached_value: Any = None,
    ) -> Any:
        """Evaluate a cell's formula."""
        if self.config.mode == FormulaEvaluationMode.DISABLED:
            return cached_value

        if self.config.mode == FormulaEvaluationMode.CACHED_ONLY:
            return cached_value

        if (
            self.config.mode == FormulaEvaluationMode.CACHED_WITH_FALLBACK
            and cached_value is not None
        ):
            return cached_value

        coord = f"{get_column_letter(col)}{row}"
        cell_ref = f"{sheet}!{coord}"

        if cell_ref in self._cache:
            return self._cache[cell_ref]

        if cell_ref in self._eval_stack:
            cycle = [*self._eval_stack, cell_ref]
            return self._handle_circular_ref(cycle, cached_value)

        cycle_key = (sheet.upper(), coord.upper())
        if cycle_key in self._circular_cells:
            return self._handle_circular_ref(list(self._circular_cells[cycle_key]), cached_value)

        if len(self._eval_stack) > self.config.max_depth:
            raise FormulaError(
                f"Evaluation depth exceeded ({self.config.max_depth})",
                cell_ref=cell_ref,
            )

        self._eval_stack.append(cell_ref)

        try:
            result = self._evaluate_formula(cell_ref)
            self._cache[cell_ref] = result
            return result
        finally:
            self._eval_stack.pop()

    def _ensure_solution(self) -> None:
        """Run ``model.calculate()`` once per loaded workbook and index its outputs."""
        if self._formulas_solution is not None or self._formulas_model is None:
            return
        import schedula as sh
        from formulas.excel import Ranges

        solution = self._formulas_model.calculate()
        self._formulas_solution = solution
        self._cell_solutions, self._range_solutions = _index_solution(
            solution,
            sh_mod=sh,
            ranges_cls=Ranges,
            formula_outputs=set(self._formulas_model.cells),
        )

    def _lookup_solution(self, sheet: str, coord: str) -> tuple[bool, Any]:
        """Resolve a single cell or array-formula slice from the cached ``Solution``."""
        import schedula as sh
        from formulas.excel import Ranges, XlError

        sheet_key = sheet.upper()
        coord_key = coord.upper()
        if (sheet_key, coord_key) in self._cell_solutions:
            raw = self._cell_solutions[(sheet_key, coord_key)]
            return True, _unwrap_formula_value(
                raw,
                empty_token=sh.EMPTY,
                token_cls=sh.Token,
                xl_error_cls=XlError,
                ranges_cls=Ranges,
            )

        candidates = self._range_solutions.get(sheet_key)
        if not candidates:
            return False, None
        row, col = coordinate_to_tuple(coord_key)
        for r1, c1, r2, c2, arr in candidates:
            if r1 <= row <= r2 and c1 <= col <= c2:
                matrix = arr.value if isinstance(arr, Ranges) else arr
                raw = matrix[row - r1, col - c1]
                return True, _unwrap_formula_value(
                    raw,
                    empty_token=sh.EMPTY,
                    token_cls=sh.Token,
                    xl_error_cls=XlError,
                    ranges_cls=Ranges,
                )
        return False, None

    def _evaluate_formula(self, cell_ref: str) -> Any:
        """Evaluate formula using the loaded ``formulas`` model."""
        if self._formulas_model is not None and "!" in cell_ref:
            try:
                self._ensure_solution()
                sheet, coord = cell_ref.rsplit("!", 1)
                found, value = self._lookup_solution(sheet, coord)
                if found:
                    return value
            except Exception as exc:
                log.debug("formulas evaluation failed for %s: %s", cell_ref, exc)

        if self.config.raise_on_unsupported:
            raise UnsupportedFunctionError("UNKNOWN", cell_ref)

        return self.config.unsupported_value

    def _handle_circular_ref(
        self,
        cycle: list[str],
        cached_value: Any,
    ) -> Any:
        """Handle circular reference based on strategy."""
        if self.config.circular_strategy == CircularRefStrategy.ERROR:
            raise CircularReferenceError(
                "Circular reference detected",
                cycle=cycle,
            )

        if self.config.circular_strategy == CircularRefStrategy.RETURN_CACHED:
            if cached_value is not None:
                return cached_value
            raise CircularReferenceError(
                "Circular reference with no cached value",
                cycle=cycle,
            )

        if self.config.circular_strategy == CircularRefStrategy.ITERATE:
            cell_ref = cycle[-1]
            if cell_ref in self._cache:
                return self._cache[cell_ref]
            if cached_value is not None:
                return cached_value
            return 0

        return cached_value

    def register_function(self, name: str, func: Callable[..., Any]) -> None:
        """Register a custom Excel function with automatic ``Ranges`` scalar unwrapping."""
        key = name.upper()
        self._custom_functions[key] = func

        if self.formulas_available:
            try:
                from formulas.excel import Ranges

                functions = self._formulas.get_functions()
                functions[key] = _wrap_custom_function(func, ranges_cls=Ranges)
            except Exception as exc:
                log.warning("Failed to register %s with formulas: %s", name, exc)
                return

            self.clear_cache()
            if self._current_file is not None and self._current_file.exists():
                path = self._current_file
                self._current_file = None
                self.load_workbook(path)

    def clear_cache(self) -> None:
        """Clear evaluation cache and cached ``Solution``."""
        self._cache.clear()
        self._eval_stack.clear()
        self._formulas_solution = None
        self._cell_solutions.clear()
        self._range_solutions.clear()

    def close(self) -> None:
        """Release the loaded formula model and cached results."""
        self.clear_cache()
        self._formulas_model = None
        self._circular_cells.clear()
        self._current_file = None
