"""XLS file handler for legacy Excel formats."""

# ============================================================================
# Imports
# ============================================================================

from __future__ import annotations

import io
from collections.abc import Iterator
from contextlib import ExitStack, closing, contextmanager
from typing import Any

import numpy as np
import pandas as pd
from python_calamine import CalamineError

from messy_xlsx._source import SourceHandle
from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.parsing.base_handler import (
    FileSource,
    FormatHandler,
    ParseOptions,
)

# ============================================================================
# Direct xlrd fallback helpers (pandas 4.0 removes pd.ExcelFile engine="xlrd")
# ============================================================================


def _convert_xlrd_cell(cell_type: int, value: Any, datemode: int, xlrd_mod: Any) -> Any:
    """Convert one xlrd cell to the same Python scalar representation as Calamine."""
    if cell_type in (xlrd_mod.XL_CELL_EMPTY, xlrd_mod.XL_CELL_BLANK, xlrd_mod.XL_CELL_ERROR):
        return np.nan
    if cell_type == xlrd_mod.XL_CELL_NUMBER:
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value
    if cell_type == xlrd_mod.XL_CELL_DATE:
        try:
            dt_val = xlrd_mod.xldate_as_datetime(value, datemode)
        except (OverflowError, ValueError):
            return value
        if isinstance(value, (int, float)) and 0 <= value < 1.0:
            return dt_val.time()
        return dt_val
    if cell_type == xlrd_mod.XL_CELL_BOOLEAN:
        return bool(value)
    return value


def _unique_xls_headers(raw_header: list[Any]) -> list[Any]:
    """Match pandas.read_excel header preservation and collision-safe deduplication."""
    initial: list[Any] = []
    for idx, val in enumerate(raw_header):
        is_empty = val is None or val == "" or (isinstance(val, float) and np.isnan(val))
        initial.append(f"Unnamed: {idx}" if is_empty else val)

    # Match pandas dedup_names: avoid colliding with any later explicit label.
    all_labels: set[Any] = set(initial)
    counts: dict[Any, int] = {}
    used: set[Any] = set()
    names: list[Any] = []
    for label in initial:
        if label not in used:
            counts[label] = 0
            used.add(label)
            names.append(label)
            continue
        suffix = counts.get(label, 0) + 1
        candidate = f"{label}.{suffix}"
        while candidate in used or candidate in all_labels:
            suffix += 1
            candidate = f"{label}.{suffix}"
        counts[label] = suffix
        used.add(candidate)
        names.append(candidate)
    return names


def _is_na_cell(val: Any, na_tokens: frozenset[str], has_nonempty_na: bool) -> bool:
    if isinstance(val, str):
        return val in na_tokens
    if (
        has_nonempty_na
        and isinstance(val, (int, float))
        and not isinstance(val, bool)
        and not (isinstance(val, float) and np.isnan(val))
    ):
        return str(val) in na_tokens
    return False


def _apply_na_tokens(rows: list[list[Any]], na_tokens: frozenset[str]) -> list[list[Any]]:
    """Replace configured missing-value text and numeric tokens with NaN."""
    has_nonempty = bool(na_tokens - {""})
    return [
        [np.nan if _is_na_cell(val, na_tokens, has_nonempty) else val for val in row]
        for row in rows
    ]


class _XlrdBook:
    """Thin resource-managed wrapper around ``xlrd.Book`` matching ``pd.ExcelFile``."""

    def __init__(self, book: Any, xlrd_mod: Any) -> None:
        self._book = book
        self._xlrd = xlrd_mod

    @property
    def sheet_names(self) -> list[str]:
        return list(self._book.sheet_names())

    def close(self) -> None:
        self._book.release_resources()

    def parse_sheet(self, sheet: str | int, options: ParseOptions) -> pd.DataFrame:
        ws = (
            self._book.sheet_by_index(sheet)
            if isinstance(sheet, int)
            else self._book.sheet_by_name(sheet)
        )
        if ws.nrows == 0 or ws.ncols == 0:
            return pd.DataFrame()

        datemode = self._book.datemode
        xlrd_mod = self._xlrd
        rows = [
            [
                _convert_xlrd_cell(ws.cell_type(r, c), ws.cell_value(r, c), datemode, xlrd_mod)
                for c in range(ws.ncols)
            ]
            for r in range(ws.nrows)
        ]

        if options.skip_rows > 0:
            rows = rows[options.skip_rows :]

        na_tokens = frozenset(["", *options.na_values])
        if options.header_rows == 1:
            if not rows:
                return pd.DataFrame()
            columns = _unique_xls_headers(rows[0])
            data_rows = rows[1:]
            if options.skip_footer > 0:
                data_rows = data_rows[: -options.skip_footer]
            data_rows = _apply_na_tokens(data_rows, na_tokens)
            return pd.DataFrame(data_rows, columns=columns)

        if options.skip_footer > 0:
            rows = rows[: -options.skip_footer]
        rows = _apply_na_tokens(rows, na_tokens)
        if not rows:
            return pd.DataFrame(columns=range(ws.ncols), dtype=object)
        return pd.DataFrame(rows, dtype=object)


def _open_xlrd_book(source: SourceHandle, primary_error: Exception) -> _XlrdBook:
    """Open an XLS source directly via optional ``xlrd`` without pandas' deprecated wrapper."""
    try:
        import xlrd
    except ImportError:
        raise primary_error from None
    raw = source.read_bytes()
    if not raw:
        raise ValueError("Empty XLS stream")
    book = xlrd.open_workbook(file_contents=raw, formatting_info=False, logfile=io.StringIO())
    return _XlrdBook(book, xlrd)


# ============================================================================
# Core
# ============================================================================


class XLSHandler(FormatHandler):
    """Handler for legacy XLS files (Excel 97-2003)."""

    _accepts_source_handle = True

    def can_handle(self, format_type: str) -> bool:
        """Check if this handler can process the format."""
        return format_type == "xls"

    def parse(
        self,
        file_source: FileSource | SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Parse XLS file to DataFrame."""
        source = SourceHandle.coerce(file_source)
        try:
            return self._parse_source(source, sheet, options)
        finally:
            if source is not file_source:
                source.close()

    @contextmanager
    def _open_book(self, source: SourceHandle) -> Iterator[pd.ExcelFile | _XlrdBook]:
        """Try Calamine first, then fall back directly to optional ``xlrd``."""
        with ExitStack() as stack:
            backend = stack.enter_context(source.open_backend())
            book: pd.ExcelFile | _XlrdBook
            try:
                book = pd.ExcelFile(backend, engine="calamine")
            except (CalamineError, ValueError) as exc:
                stack.close()
                book = _open_xlrd_book(source, exc)
            with closing(book):
                yield book

    def _parse_source(
        self,
        source: SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Keep text IDs and missing tokens available until normalization."""
        try:
            with self._open_book(source) as book:
                if isinstance(book, _XlrdBook):
                    df = book.parse_sheet(sheet or 0, options)
                else:
                    df = pd.read_excel(
                        book,
                        sheet_name=sheet or 0,
                        skiprows=options.skip_rows,
                        skipfooter=options.skip_footer,
                        na_values=["", *options.na_values],
                        keep_default_na=False,
                        dtype=object,
                        header=0 if options.header_rows == 1 else None,
                    )
        except PermissionError as e:
            raise FileError(
                f"Permission denied: {source.description}",
                file_path=source.description,
                operation="open",
            ) from e
        except Exception as e:
            raise FormatError(
                f"Cannot parse XLS file: {e}",
                file_path=source.description,
                detected_format="xls",
            ) from e

        if options.header_rows > 1:
            if len(df) < options.header_rows:
                raise FormatError(
                    "XLS has fewer rows than requested headers",
                    file_path=source.description,
                    detected_format="xls",
                )
            df, columns = self._generate_column_names(df, options.header_rows)
            df.columns = columns
            df = df.reset_index(drop=True)
        elif options.header_rows == 0:
            df.columns = [f"col_{i}" for i in range(len(df.columns))]

        if options.max_rows is not None:
            df = df.iloc[: options.max_rows]

        return df.infer_objects()

    def get_sheet_names(self, file_source: FileSource | SourceHandle) -> list[str]:
        """Get list of sheet names."""
        source = SourceHandle.coerce(file_source)
        try:
            with self._open_book(source) as book:
                return list(book.sheet_names)
        except PermissionError as e:
            raise FileError(
                f"Permission denied: {source.description}",
                file_path=source.description,
                operation="get_sheets",
            ) from e
        except Exception:
            return ["Sheet1"]
        finally:
            if source is not file_source:
                source.close()

    def validate(self, file_source: FileSource | SourceHandle) -> tuple[bool, str | None]:
        """Validate that file can be parsed."""
        source = SourceHandle.coerce(file_source)
        try:
            with self._open_book(source):
                return True, None
        except Exception as e:
            return False, str(e)
        finally:
            if source is not file_source:
                source.close()
