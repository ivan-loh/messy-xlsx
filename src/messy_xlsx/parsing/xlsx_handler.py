"""Read XLSX/XLSM values with calamine, streaming openpyxl for advanced features."""

# ============================================================================
# Imports
# ============================================================================

import logging
from collections.abc import Collection
from contextlib import ExitStack, closing
from dataclasses import replace
from datetime import date, datetime, time, timedelta
from itertools import compress, islice
from math import isfinite
from typing import Any

import pandas as pd
from openpyxl.utils import range_boundaries
from openpyxl.utils.datetime import WINDOWS_EPOCH
from openpyxl.xml.constants import MAX_COLUMN, MAX_ROW
from python_calamine import CalamineError, CalamineSheet
from python_calamine import load_workbook as load_calamine_workbook

from messy_xlsx._excel_reader import load_workbook
from messy_xlsx._ooxml import _MAX_GRID_CELLS
from messy_xlsx._source import SourceHandle
from messy_xlsx._window import native_table_mode, read_window
from messy_xlsx._worksheet import (
    _SheetRead,
    active_worksheet,
    calamine_sheet,
    hidden_dimensions,
    merged_ranges,
    native_workbook,
    release_single_sheet_book,
    worksheet_parser,
)
from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.parsing.base_handler import (
    FileSource,
    FormatHandler,
    ParseOptions,
)

logger = logging.getLogger(__name__)

# Keep native conversion bounded on tall sheets without making shallow, wide
# sheets pay the per-column cost of constructing a frame for every few rows.
_BATCH_CELLS = 128 * 1024
_MIN_BATCH_ROWS = 512
_LAST_DATE_SERIAL = (datetime.max - WINDOWS_EPOCH).days


def _check_grid_limit(rows: int, cols: int) -> None:
    """Reject rectangular grid materializations above the safety cap."""
    if rows > 0 and cols > 0 and rows * cols > _MAX_GRID_CELLS:
        raise FormatError(
            f"Worksheet grid ({rows}x{cols}) exceeds safety limit ({_MAX_GRID_CELLS} cells)",
            detected_format="xlsx",
        )


# ============================================================================
# Core
# ============================================================================


class XLSXHandler(FormatHandler):
    """Handler for XLSX and XLSM files."""

    _accepts_source_handle = True

    def can_handle(self, format_type: str) -> bool:
        return format_type in ("xlsx", "xlsm")

    def parse(
        self,
        file_source: FileSource | SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Parse XLSX/XLSM file to DataFrame."""
        source = SourceHandle.coerce(file_source)
        try:
            if options.data_only and options.cell_range and sheet:
                selected = self._read_selection(source, sheet, options)
                if selected is not None:
                    return selected
            can_filter = not options.ignore_hidden or options._hidden_dimensions is not None
            if options.data_only and can_filter and not options.cell_range:
                try:
                    return self._read_cached_frame(source, sheet, options)
                except OSError:
                    if source.is_stream:
                        raise
                except (CalamineError, ValueError, OverflowError) as exc:
                    logger.debug("Retrying XLSX read with openpyxl: %s", exc)
            return self._parse_openpyxl(source, sheet, options)
        finally:
            if source is not file_source:
                source.close()

    def _read_selection(
        self, source: SourceHandle, sheet: str, options: ParseOptions
    ) -> pd.DataFrame | None:
        left, top, right, bottom = self._bounds(options.cell_range)
        if right is None or bottom is None:
            return None
        bounds = left, top, right, bottom
        pending = active_worksheet(source, sheet)
        if pending is not None and pending.tables and pending.layout is not None:
            if pending.decoded is None:
                return None
            if not pending.last_row:
                mode = native_table_mode(source)
                if mode is None:
                    pending.decoded = None
                    return None
                pending.date_styles = mode == "dates"
            try:
                return self._read_table(pending, options, bounds)
            except (CalamineError, ValueError, OverflowError):
                # XML preserves both cell styles and exact integer values.
                pending.records = pending.decoded = None
                return None
        if (right - left + 1) * (bottom - top + 1) > _BATCH_CELLS:
            return None
        release_single_sheet_book(source)
        rows = read_window(source, sheet, bounds)
        return self._to_frame(rows, options) if rows is not None else None

    def _read_table(
        self,
        pending: _SheetRead,
        options: ParseOptions,
        bounds: tuple[int, int, int, int],
    ) -> pd.DataFrame | None:
        """Walk ordered tables once, preserving per-table dtype inference."""
        left, top, right, bottom = bounds
        ws = pending.decoded
        if ws is None or top <= pending.last_row or ws.start is None or ws.end is None:
            return None
        if left <= ws.start[1] or right > ws.end[1] + 1 or bottom > ws.end[0] + 1:
            return None
        start, end = left - 1 - ws.start[1], right - ws.start[1]
        _check_grid_limit(bottom - top + 1, right - left + 1)
        full_width = start == 0 and end == ws.width
        if pending.records is None and full_width and bottom == ws.end[0] + 1:
            # A single tall table can use the same bounded batches as a sheet.
            # Keep the existing iterator when the last of several tables ends
            # at the bottom of the worksheet.
            batch_rows = max(_MIN_BATCH_ROWS, _BATCH_CELLS // ws.width)
            data_start = top - 1 + options.header_rows
            data_end = bottom - options.skip_footer
            if data_end - data_start > 2 * batch_rows:
                return self._batched_frame(
                    ws,
                    replace(options, skip_rows=top - 1),
                    batch_rows,
                    data_start,
                    data_end,
                    check_dates=pending.date_styles,
                )
        if pending.records is None:
            pending.records = ws.iter_rows()
        records = islice(pending.records, top - 1 - pending.last_row, bottom - pending.last_row)
        rows = list(records) if full_width else [row[start:end] for row in records]
        pending.last_row = bottom
        self._clean_cached_values(rows, options, check_dates=pending.date_styles)
        return self._to_frame(rows, options, native=True)

    def _read_cached_frame(
        self,
        source: SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Keep per-cell types, including mixed columns and leading-zero text IDs."""
        hidden = options._hidden_dimensions if options.ignore_hidden else None
        with calamine_sheet(source, sheet) as ws:
            limit = MAX_ROW
            if options.max_rows is not None:
                limit = max(
                    1,
                    options.skip_rows
                    + options.header_rows
                    + options.max_rows
                    + options.skip_footer,
                )
                if hidden is not None:
                    # The output limit counts visible rows. Hidden rows can
                    # occur before the header or anywhere within the window.
                    limit = min(MAX_ROW, limit + len(hidden[0]))
            merged = [
                (r1 + 1, c1 + 1, min(r2 + 1, limit), c2 + 1)
                for (r1, c1), (r2, c2) in ws.merged_cell_ranges or []
                if r1 < limit
            ]
            if ws.end is not None:
                _check_grid_limit(min(ws.end[0] + 1, limit), ws.end[1] + 1)
            if not merged and not (hidden and any(hidden)) and ws.start == (0, 0):
                batch_rows = max(_MIN_BATCH_ROWS, _BATCH_CELLS // ws.width)
                end = min(ws.height, limit) - options.skip_footer
                start = options.skip_rows + options.header_rows
                if end - start > 2 * batch_rows:
                    _check_grid_limit(end - start, ws.width)
                    return self._batched_frame(ws, options, batch_rows, start, end)
            rows = self._native_rows(ws, limit)

        # Exiting the context closes the file, but this local reference
        # still owns the native rectangle while merges expand the Python grid.
        del ws

        if merged:
            self._apply_merges(rows, merged, options.merge_strategy)
        if hidden is not None:
            rows = self._visible_rows(rows, *hidden)
        self._clean_cached_values(rows, options)
        return self._to_frame(rows, options, native=True)

    def _batched_frame(
        self,
        ws: CalamineSheet,
        options: ParseOptions,
        batch_rows: int,
        start: int,
        end: int,
        *,
        check_dates: bool = False,
    ) -> pd.DataFrame:
        """Convert an ordinary rectangle without holding a second Python grid."""
        records = ws.iter_rows()
        header = list(islice(records, options.skip_rows, start))
        if header:
            self._clean_cached_values(header, options, check_dates=check_dates)
            _, columns = self._generate_column_names(
                pd.DataFrame(header, dtype=object), options.header_rows
            )
        else:
            columns = [f"col_{idx}" for idx in range(ws.width)]

        frames: list[pd.DataFrame] = []
        changed: set[int] = set()
        for offset in range(start, end, batch_rows):
            rows = list(islice(records, min(batch_rows, end - offset)))
            self._clean_cached_values(rows, options, offset, check_dates=check_dates)
            part = pd.DataFrame(rows)
            del rows
            if not frames:
                dtypes = part.dtypes
            else:
                current = part.dtypes
                for index in dtypes.index[dtypes != current]:
                    if dtypes[index].kind not in "if" or current[index].kind not in "if":
                        changed.add(index)
            frames.append(part)

        if changed:
            # Never cast earlier numeric or date batches to object. That
            # would box nullable integers as floats and dates as Timestamps.
            positions = sorted(changed)
            frames = [frame.drop(columns=positions) for frame in frames]
        frame = pd.concat(frames, ignore_index=True)
        del frames
        if changed:
            original = self._read_changed_columns(
                ws, options, positions, range(start, end, batch_rows)
            )
            frame = pd.concat([frame, original], axis=1).reindex(columns=range(ws.width))
        frame.columns = columns
        return frame

    def _read_changed_columns(
        self, ws: CalamineSheet, options: ParseOptions, positions: list[int], batches: range
    ) -> pd.DataFrame:
        """Re-infer only unstable columns from the same decoded worksheet."""
        values: dict[int, list[Any]] = {i: [] for i in positions}
        records = islice(ws.iter_rows(), batches.start, batches.stop)
        for offset in batches:
            rows = [[row[i] for i in positions] for row in islice(records, batches.step)]
            self._clean_cached_values(rows, options, offset)
            for i, column in zip(positions, zip(*rows, strict=True), strict=True):
                values[i].extend(column)
        return pd.DataFrame(values)

    @staticmethod
    def _native_rows(ws: CalamineSheet, limit: int) -> list[list[Any]]:
        """Preserve physical offsets without copying the entire native range."""
        start, end = ws.start, ws.end
        if start is None or end is None:
            return []
        _check_grid_limit(min(end[0] + 1, limit), end[1] + 1)
        leading_rows, leading_cols = start
        if end[0] >= limit:
            # The iterator includes leading rows, but omits leading columns.
            padding = [None] * leading_cols
            return [padding + row for row in islice(ws.iter_rows(), limit)]

        # skip_empty_area=False rebuilds the Rust rectangle for non-A1 data.
        # Pad the existing Python rows instead, before expanding any merges.
        rows: list[list[Any]] = ws.to_python()
        if leading_cols:
            padding = [None] * leading_cols
            for row in rows:
                row[:0] = padding
        if leading_rows:
            rows[:0] = [[None] * (end[1] + 1) for _ in range(leading_rows)]
        return rows

    @staticmethod
    def _clean_cached_values(
        rows: list[list[Any]], options: ParseOptions, offset: int = 0, *, check_dates: bool = False
    ) -> None:
        """Unwrap calamine's empty strings, dates and numeric doubles in one pass."""
        # Calamine already emits an empty value for typed Excel errors.
        # A literal text cell containing an error code is still text.
        na_values = set(options.na_values or [])
        data_start = options.skip_rows + options.header_rows
        for idx, row in enumerate(rows, offset):
            for col, value in enumerate(row):
                if isinstance(value, str):
                    if not value or (idx >= data_start and value in na_values):
                        row[col] = None
                elif check_dates and (
                    isinstance(value, (datetime, time, timedelta))
                    or (isinstance(value, (float, int)) and value > _LAST_DATE_SERIAL)
                ):
                    # Calamine rounds fractional serials before returning them.
                    # Even midnight can be a rounded timestamp from the prior
                    # day. Exact whole days arrive as date and stay native.
                    # A negative date can appear as a time, and an overflowing
                    # date as a plain number. XML retains the styled serial.
                    raise ValueError("Ambiguous Excel date serial")
                elif isinstance(value, float) and value.is_integer():
                    if abs(value) >= 2**53:
                        # A numeric XML integer may have lost precision in f64.
                        raise ValueError("Integer outside exact binary64 range")
                    row[col] = int(value)
                elif options.cell_range and isinstance(value, float) and not isfinite(value):
                    # Let the XML reader distinguish a malformed literal
                    # such as NaN from an overflowing scientific number.
                    raise ValueError("Non-finite table value")
                elif isinstance(value, date) and not isinstance(value, datetime):
                    row[col] = datetime.combine(value, datetime.min.time())

    def _parse_openpyxl(
        self,
        source: SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Fallback path using openpyxl for advanced features."""
        file_desc = source.description

        with ExitStack() as stack:
            try:
                backend_source = stack.enter_context(source.open_backend(ooxml=True))
                wb = load_workbook(
                    backend_source, read_only=True, data_only=options.data_only, keep_links=False
                )
            except PermissionError as e:
                raise FileError(
                    f"Permission denied: {file_desc}", file_path=file_desc, operation="open"
                ) from e
            except Exception as e:
                raise FormatError(f"Cannot open Excel file: {e}", file_path=file_desc) from e

            # Close the workbook before the borrowed source view is restored or
            # released. This matters for read-only openpyxl archives.
            stack.callback(wb.close)
            ws = self._resolve_worksheet(wb, sheet, file_desc)

            data = self._read_worksheet(ws, options)

        return self._to_frame(data, options)

    def _resolve_worksheet(self, wb: Any, sheet: str | None, file_desc: str) -> Any:
        if not sheet:
            sheets = getattr(wb, "_sheets", None) or wb.worksheets
            if not sheets:
                raise FormatError("Workbook contains no worksheets", file_path=file_desc)
            return sheets[0]
        if sheet not in wb.sheetnames:
            raise FormatError(
                f"Sheet '{sheet}' not found", file_path=file_desc, detected_format="xlsx"
            )
        return wb[sheet]

    def _read_worksheet(self, ws: Any, options: ParseOptions) -> list[list[Any]]:
        """Read only the requested sheet, including visibility and merge metadata."""
        if not hasattr(ws, "_get_source"):
            return []
        left, top, right, bottom = self._bounds(options.cell_range)
        with worksheet_parser(ws) as parser:
            rows = self._read_rows(parser, left, top, right, bottom)
            merged = merged_ranges(parser)

        if options.cell_range and merged:
            merged = self._clip_merges(
                ws, merged, rows, (left, top, right, bottom), options.merge_strategy
            )
        if merged:
            self._apply_merges(rows, merged, options.merge_strategy)
        if options.ignore_hidden:
            rows = self._visible_rows(rows, *hidden_dimensions(parser), top=top, left=left)
        return rows

    @staticmethod
    def _visible_rows(
        rows: list[list[Any]],
        hidden_rows: Collection[int],
        hidden_cols: Collection[int],
        *,
        top: int = 1,
        left: int = 1,
    ) -> list[list[Any]]:
        """Filter physical coordinates after propagating any hidden merge anchor."""
        if hidden_rows:
            excluded = set(hidden_rows)
            rows = [row for i, row in enumerate(rows, top) if i not in excluded]
        if hidden_cols and rows:
            excluded = set(hidden_cols)
            visible = [i + left not in excluded for i in range(len(rows[0]))]
            for i, row in enumerate(rows):
                rows[i] = list(compress(row, visible))
        return rows

    @staticmethod
    def _bounds(cell_range: str | None) -> tuple[int, int, int | None, int | None]:
        if not cell_range:
            return 1, 1, None, None
        try:
            left, top, right, bottom = range_boundaries(cell_range)
            if left is not None and not (1 <= left <= right <= MAX_COLUMN):
                raise ValueError
            if top is not None and not (1 <= top <= bottom <= MAX_ROW):
                raise ValueError
            return left or 1, top or 1, right, bottom
        except ValueError as exc:
            raise FormatError(f"Invalid cell range: {cell_range}", detected_format="xlsx") from exc

    @staticmethod
    def _pad_rows(rows: list[list[Any]], height: int, width: int) -> list[list[Any]]:
        _check_grid_limit(height, width)
        while len(rows) < height:
            rows.append([])
        for row in rows:
            if len(row) < width:
                row.extend([None] * (width - len(row)))
        return rows

    @staticmethod
    def _read_rows(
        parser: Any, left: int, top: int, right: int | None, bottom: int | None
    ) -> list[list[Any]]:
        """Keep a requested window bounded even when distant cells have styling."""
        rows: list[list[Any]] = []
        width = right - left + 1 if right else 0
        if right and bottom:
            _check_grid_limit(bottom - top + 1, width)
        limit = right or MAX_COLUMN
        for idx, cells in parser.parse():
            if not cells or idx < top or idx > (bottom or MAX_ROW):
                continue
            row_values = [
                (cell["column"] - left, None if cell["data_type"] == "e" else cell["value"])
                for cell in cells
                if left <= cell["column"] <= limit
            ]
            if not row_values:
                continue
            width = max(width, max(col for col, _value in row_values) + 1)
            _check_grid_limit(max(len(rows), idx - top + 1), width)
            while len(rows) <= idx - top:
                rows.append([])
            row: list[Any] = [None] * width
            for col, value in row_values:
                row[col] = value
            rows[idx - top] = row
        height = max(len(rows), bottom - top + 1) if bottom else len(rows)
        return XLSXHandler._pad_rows(rows, height, width)

    def _clip_merges(
        self,
        ws: Any,
        merged: list[tuple[int, int, int, int]],
        rows: list[list[Any]],
        bounds: tuple[int, int, int | None, int | None],
        strategy: str,
    ) -> list[tuple[int, int, int, int]]:
        """Project physical ranges into the requested window, retaining outside anchors."""
        left, top, right, bottom = bounds
        clipped = []
        anchors: dict[tuple[int, int], tuple[int, int]] = {}
        for r1, c1, r2, c2 in merged:
            row, col = max(r1, top), max(c1, left)
            end_row, end_col = min(r2, bottom or MAX_ROW), min(c2, right or MAX_COLUMN)
            if row > end_row or col > end_col:
                continue
            clipped.append((row - top + 1, col - left + 1, end_row - top + 1, end_col - left + 1))
            if strategy == "fill" and (row, col) != (r1, c1):
                anchors[r1, c1] = row - top, col - left

        # Merge references are stored after the rows in OOXML. Only re-read
        # values when the selection actually crosses a merge boundary.
        if anchors:
            self._extend_rows(rows, clipped)
            with worksheet_parser(ws) as parser:
                for idx, cells in parser.parse():
                    for cell in cells:
                        target = anchors.pop((idx, cell["column"]), None)
                        if target is not None:
                            row_idx, col_idx = target
                            rows[row_idx][col_idx] = (
                                None if cell["data_type"] == "e" else cell["value"]
                            )
                    if not anchors:
                        break
        return clipped

    @staticmethod
    def _extend_rows(rows: list[list[Any]], ranges: list[tuple[int, int, int, int]]) -> None:
        width = max(len(rows[0]) if rows else 0, max(r[3] for r in ranges))
        height = max(len(rows), max(r[2] for r in ranges))
        _check_grid_limit(height, width)
        if rows and len(rows[0]) < width:
            for row in rows:
                row.extend([None] * (width - len(row)))
        while len(rows) < height:
            rows.append([None] * width)

    def _apply_merges(
        self,
        rows: list[list[Any]],
        ranges: list[tuple[int, int, int, int]],
        strategy: str,
    ) -> None:
        """Fill the row buffers directly, without creating extra worksheet cells."""
        if strategy == "skip":
            return
        self._extend_rows(rows, ranges)
        for r1, c1, r2, c2 in ranges:
            anchor = rows[r1 - 1][c1 - 1]
            fill = anchor if strategy == "fill" else None
            values = [fill] * (c2 - c1 + 1)
            for row_idx in range(r1 - 1, r2):
                rows[row_idx][c1 - 1 : c2] = values
            rows[r1 - 1][c1 - 1] = anchor

    def _to_frame(
        self, rows: list[list[Any]], options: ParseOptions, *, native: bool = False
    ) -> pd.DataFrame:
        """Remove metadata and headers before pandas infers data column types."""
        if not rows:
            return pd.DataFrame()
        width = len(rows[0])
        if options.skip_rows and not options.cell_range:
            del rows[: options.skip_rows]
        if options.skip_footer:
            del rows[-options.skip_footer :]

        if 0 < options.header_rows <= len(rows):
            headers = pd.DataFrame(rows[: options.header_rows], dtype=object)
            _, columns = self._generate_column_names(headers, options.header_rows)
            del rows[: options.header_rows]
        else:
            columns = [f"col_{idx}" for idx in range(width)]
        if options.max_rows is not None:
            del rows[options.max_rows :]

        if native:
            return pd.DataFrame(rows, columns=columns)
        return self._openpyxl_frame(rows, columns, set(options.na_values or []))

    @staticmethod
    def _openpyxl_frame(
        rows: list[list[Any]], columns: list[str], na_values: set[str]
    ) -> pd.DataFrame:
        exact_integers: set[int] = set()
        for row in rows:
            for col, value in enumerate(row):
                if isinstance(value, str) and value in na_values:
                    row[col] = None
                elif isinstance(value, float) and value.is_integer() and abs(value) < 2**53:
                    # Use the same integer spelling as the cached reader when
                    # a mixed numeric/text column is later coerced to strings.
                    row[col] = int(value)
                elif isinstance(value, int) and abs(value) >= 2**53:
                    exact_integers.add(col)

        frame = pd.DataFrame(rows, columns=columns)
        # Pandas otherwise casts a nullable integer column to float, undoing
        # the exact XML integer read performed by the openpyxl fallback.
        for col in exact_integers:
            if pd.api.types.is_float_dtype(frame.dtypes.iloc[col]):
                values = [row[col] for row in rows]
                use_int64 = all(
                    v is None or (isinstance(v, int) and -(2**63) <= v < 2**63) for v in values
                )
                # A mixed numeric column may already be exact as float64.
                # Forcing it to object would later stringify its numbers.
                if not use_int64 and all(not isinstance(v, int) or float(v) == v for v in values):
                    continue
                frame.isetitem(col, pd.array(values, dtype="Int64" if use_int64 else object))
        return frame

    # -------------------------------------------------------------------------
    # Public API
    # -------------------------------------------------------------------------

    def get_sheet_names(self, file_source: FileSource | SourceHandle) -> list[str]:
        """Get list of sheet names."""
        source = SourceHandle.coerce(file_source)
        try:
            file_desc = source.description
            try:
                with native_workbook(source, load_calamine_workbook) as workbook:
                    return list(workbook.sheet_names)
            except OSError:
                if source.is_stream:
                    raise
            except (CalamineError, ValueError, RuntimeError) as e:
                logger.debug("calamine sheet name read failed, falling back to openpyxl: %s", e)

            # Keep the openpyxl workbook inside the borrowed source lifetime.
            try:
                with (
                    source.open_backend(ooxml=True) as backend_source,
                    closing(load_workbook(backend_source, read_only=True)) as wb,
                ):
                    return list(wb.sheetnames)
            except PermissionError as e:
                raise FileError(
                    f"Permission denied: {file_desc}",
                    file_path=file_desc,
                    operation="get_sheets",
                ) from e
            except Exception as e:
                raise FormatError(f"Cannot read sheet names: {e}", file_path=file_desc) from e
        finally:
            if source is not file_source:
                source.close()

    def validate(self, file_source: FileSource | SourceHandle) -> tuple[bool, str | None]:
        """Validate that file can be parsed."""
        source = SourceHandle.coerce(file_source)
        try:
            with native_workbook(source, load_calamine_workbook):
                return True, None
        except Exception as e:
            return False, str(e)
        finally:
            if source is not file_source:
                source.close()
