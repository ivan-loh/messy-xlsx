"""Structure analysis for Excel sheets."""

# ============================================================================
# Imports
# ============================================================================

import re
from collections import Counter, deque
from collections.abc import Iterable, Sequence
from contextlib import ExitStack
from dataclasses import dataclass, field
from itertools import islice
from typing import IO, Any, NamedTuple
from xml.etree.ElementTree import ParseError
from xml.parsers import expat
from zipfile import BadZipFile, ZipFile

import openpyxl
from openpyxl.cell.read_only import ReadOnlyCell
from openpyxl.styles.stylesheet import apply_stylesheet
from openpyxl.utils import coordinate_to_tuple, range_boundaries
from openpyxl.xml.constants import MAX_COLUMN
from python_calamine import CalamineError

from messy_xlsx._excel_reader import load_workbook
from messy_xlsx._ooxml import (
    _MAX_GRID_CELLS,
    _STRICT_SHEET_NS,
    SafeZipArchive,
    _parse_row_index,
    _sheet_tags,
    has_pivot_table,
    read_xml_part,
    safe_expat_parser,
    sheet_targets,
)
from messy_xlsx._source import SourceHandle, SourceInput
from messy_xlsx._window import requires_xml_text
from messy_xlsx._worksheet import (
    _SheetRead,
    active_worksheet,
    calamine_sheet,
    mark_worksheet_validated,
    merged_ranges,
    worksheet_parser,
)
from messy_xlsx.cache import StructureCache, get_structure_cache
from messy_xlsx.detection.header_detector import looks_like_pivot
from messy_xlsx.detection.locale_detector import LocaleDetector
from messy_xlsx.exceptions import FormatError, StructureError
from messy_xlsx.models import StructureInfo, TableInfo

# ============================================================================
# Config
# ============================================================================

MAX_ANALYSIS_ROWS = 10_000
MAX_SAMPLE_ROWS = 1_000


# ============================================================================
# Core
# ============================================================================


class _SampleCell(NamedTuple):
    value: Any
    number_format: str


@dataclass
class _SheetSample:
    """Transient evidence. Only the header, locale and footer need cell values."""

    region: dict[str, int]
    rows: dict[int, dict[int, Any]] = field(default_factory=dict)
    formats: dict[tuple[int, int], str] = field(default_factory=dict)
    blank_rows: list[int] = field(default_factory=list)
    sparse_columns: list[int] = field(default_factory=list)
    merged: list[tuple[int, int, int, int]] = field(default_factory=list)
    hidden_rows: list[int] = field(default_factory=list)
    hidden_cols: list[int] = field(default_factory=list)
    has_formulas: bool = False
    has_pivot_table: bool = False
    is_empty: bool = False

    def cell(self, row: int, column: int) -> _SampleCell:
        value = self.rows.get(row, {}).get(column)
        return _SampleCell(value, self.formats.get((row, column), "General"))

    def collect(self, rows: Iterable[Sequence[Any]]) -> None:
        """Sample Calamine rows, whose empty cells are represented by empty strings."""
        start, end = self.region["start_row"], self.region["end_row"]
        start_col = self.region["start_col"]
        sample_count = min(MAX_SAMPLE_ROWS, end - start + 1)
        filled = [0] * (self.region["end_col"] - start_col + 1)
        blank_sample = _blank_row_sample(start, end)
        has_non_empty = False
        for number, values in enumerate(rows, start):
            row_non_empty = False
            if number < start + 51 or number > end - 10:
                # Header and pivot detection need full rows. Locale detection
                # only uses the first 21 columns of the remaining head rows.
                cells = values[:21] if start + 20 <= number <= end - 10 else values
                self.rows[number] = {
                    col: val for col, val in enumerate(cells, start_col) if val != ""
                }
            if number < start + sample_count:
                for offset, value in enumerate(values):
                    if value != "":
                        filled[offset] += 1
                        row_non_empty = True
            elif not has_non_empty:
                row_non_empty = any(value != "" for value in values)
            if row_non_empty:
                has_non_empty = True
            if (blank_sample is None or number in blank_sample) and (
                not row_non_empty and all(value == "" for value in values)
            ):
                self.blank_rows.append(number)
        if not has_non_empty:
            self.is_empty = True
        self.sparse_columns = [
            start_col + offset for offset, count in enumerate(filled) if count < sample_count * 0.1
        ]


def _blank_row_sample(start: int, end: int) -> set[int] | None:
    """Check every row where missing a separator could change table selection."""
    total = end - start + 1
    if total <= MAX_ANALYSIS_ROWS:
        return None
    sample = set(range(start, start + 300))
    sample.update(range(end - 300, end + 1))
    for index in range(start + 300, end - 300, (total - 600) // 20):
        sample.update(range(index - 2, index + 3))
    return sample


class StructureAnalyzer:
    """Analyze Excel sheet structure."""

    _accepts_source_handle = True

    def __init__(self, cache: StructureCache | None = None):
        """Initialize analyzer."""
        self.cache = cache if cache is not None else get_structure_cache()
        self.locale_detector = LocaleDetector()

    def analyze(
        self,
        file_source: SourceInput | SourceHandle,
        sheet: str,
        force: bool = False,
        header_patterns: list[str] | None = None,
    ) -> StructureInfo:
        """Analyze sheet structure."""
        owns_handle = not isinstance(file_source, SourceHandle)
        try:
            handle = SourceHandle.coerce(file_source)
        except Exception as e:
            raise StructureError(
                f"Cannot open file for analysis: {e}",
                sheet=sheet,
                detection_phase="open",
            ) from e

        try:
            return self._analyze_handle(handle, sheet, force, header_patterns)
        finally:
            if owns_handle:
                handle.close()

    def _analyze_handle(
        self,
        handle: SourceHandle,
        sheet: str,
        force: bool,
        header_patterns: list[str] | None,
    ) -> StructureInfo:
        """Analyze one sheet through a repeatable source handle."""
        cache_variant = repr(tuple(header_patterns)) if header_patterns else ""
        file_path = handle.path

        # Only use cache for file paths (not file-like objects)
        # Table extraction needs the actual validated cell range. A cached
        # structure alone cannot tell us whether dense decoding was safe.
        pending = active_worksheet(handle, sheet)
        if file_path is not None and not force and not (pending and pending.tables):
            cached = self.cache.get(file_path, sheet, variant=cache_variant)
            if cached:
                mark_worksheet_validated(handle, sheet, cached)
                return cached

        sample = self._read_sample(handle, sheet)
        data_region = sample.region
        merged = sample.merged
        tables = self._detect_multiple_tables(sample, header_patterns)
        first = tables[0]
        metadata = self._detect_metadata_rows(sample, data_region, first.header_row)
        locale_info = self.locale_detector.detect(sample, data_region)
        start = data_region["start_row"]
        header = first.header_row or start
        is_pivot = looks_like_pivot(
            (sample.rows.get(row, {}).values() for row in range(start, start + 20)),
            header - start,
            linked=sample.has_pivot_table,
        )

        result = StructureInfo(
            data_start_row=data_region["start_row"],
            data_end_row=data_region["end_row"],
            data_start_col=data_region["start_col"],
            data_end_col=data_region["end_col"],
            header_row=first.header_row,
            header_rows_count=int(first.header_row is not None),
            header_confidence=first.confidence,
            metadata_rows=metadata,
            merged_ranges=merged,
            merged_in_headers=self._check_merged_in_headers(merged, first.header_row),
            merged_in_data=self._check_merged_in_data(merged, first.header_row),
            hidden_rows=sample.hidden_rows,
            hidden_columns=sample.hidden_cols,
            detected_locale=locale_info.locale,
            decimal_separator=locale_info.decimal_separator,
            thousands_separator=locale_info.thousands_separator,
            num_tables=len(tables),
            table_ranges=[self._table_to_dict(t) for t in tables],
            blank_rows=sample.blank_rows,
            has_formulas=sample.has_formulas,
            sparse_columns=sample.sparse_columns,
            suggested_skip_rows=(first.header_row or 1) - 1,
            suggested_skip_footer=self._suggest_skip_footer(sample, data_region),
            is_pivot=is_pivot,
            is_empty=sample.is_empty,
        )

        mark_worksheet_validated(handle, sheet, result)
        # Only cache for file paths
        if file_path:
            self.cache.put(file_path, sheet, result, variant=cache_variant)

        return result

    def _read_sample(self, handle: SourceHandle, sheet: str) -> _SheetSample:
        """Read cached values independently of formula and layout metadata."""
        with handle.open_backend() as source:
            try:
                with ZipFile(source) as archive:
                    targets = sheet_targets(archive)
                    if sheet not in targets:
                        raise StructureError(
                            f"Sheet '{sheet}' not found",
                            sheet=sheet,
                            detection_phase="sheet_lookup",
                        )
                    target, is_chartsheet = targets[sheet]
                    if is_chartsheet:
                        return _SheetSample(
                            {"start_row": 1, "end_row": 1, "start_col": 1, "end_col": 1},
                            is_empty=True,
                            blank_rows=[1],
                            sparse_columns=[1],
                        )
                    sparse, hidden_end = self._inspect_xml(
                        archive, target, active_worksheet(handle, sheet)
                    )
            except StructureError:
                raise
            except BadZipFile:
                # Preserve the regular loader's diagnostics for unreadable files.
                return self._openpyxl_sample(handle, sheet)
            except Exception as exc:
                raise StructureError(
                    f"Cannot open file for analysis: {exc}", sheet=sheet, detection_phase="open"
                ) from exc
        if sparse:
            sample = self._openpyxl_sample(handle, sheet)
        else:
            try:
                sample = self._native_sample(handle, sheet)
            except (CalamineError, ValueError, OverflowError):
                sample = self._openpyxl_sample(handle, sheet)

        # Borrow the source separately for layout so the backend can close
        # before we inspect XML, even when the decoded cells will be reused.
        with handle.open_backend() as source:
            try:
                with ZipFile(source) as archive:
                    read_xml_part(
                        archive,
                        target,
                        lambda xml: self._read_layout(xml, sample, archive, hidden_end),
                    )
                    sample.has_pivot_table = has_pivot_table(archive, target)
            except Exception as exc:
                raise StructureError(
                    f"Cannot read worksheet layout: {exc}", sheet=sheet, detection_phase="layout"
                ) from exc

        return sample

    def _inspect_xml(
        self, archive: ZipFile, target: str, pending: _SheetRead | None = None
    ) -> tuple[bool, int | None]:
        """Check sparse bounds via Expat and locate the last block with possible visibility flags.

        The second result is zero for no flags or None for an unknown bound.
        """
        size = min(archive.getinfo(target).file_size, _MAX_GRID_CELLS)
        dimension_tags = _sheet_tags("dimension")
        data_tags = _sheet_tags("sheetData")
        row_tags = _sheet_tags("row")
        cell_tags = _sheet_tags("c")
        strict_data_tag = f"{_STRICT_SHEET_NS}}}sheetData"

        def scan(xml: IO[bytes]) -> tuple[bool, int | None]:
            sparse = False
            saw_dimension = False
            declared_area = 0
            cur_row = cur_col = 0
            row_has_r = False
            min_row = min_col = max_row = max_col = 0
            validator = safe_expat_parser()

            def on_start(tag: str, attrs: dict[str, str]) -> None:
                nonlocal sparse, saw_dimension, declared_area
                nonlocal cur_row, cur_col, row_has_r, min_row, min_col, max_row, max_col
                if tag in dimension_tags:
                    saw_dimension = True
                    ref = attrs.get("ref")
                    if not ref:
                        sparse = True
                        return
                    try:
                        left, top, right, bottom = range_boundaries(ref)
                    except ValueError:
                        sparse = True
                        return
                    if left is None or top is None or right is None or bottom is None:
                        sparse = True
                        return
                    declared_area = (right - left + 1) * (bottom - top + 1)
                    if declared_area > size:
                        sparse = True
                elif tag in data_tags:
                    # Keep Strict OOXML sheets without <dimension> on Calamine when
                    # physical coordinates stay within bounds (openpyxl cannot read Strict).
                    if not saw_dimension and size <= 65536 and tag != strict_data_tag:
                        sparse = True
                elif tag in row_tags:
                    row_has_r = "r" in attrs
                    cur_row = _parse_row_index(attrs["r"]) if row_has_r else cur_row + 1
                    cur_col = 0
                    if cur_row > max_row:
                        max_row = cur_row
                elif tag in cell_tags:
                    ref = attrs.get("r")
                    if ref:
                        cell_row, cell_col = coordinate_to_tuple(ref.upper())
                        if not row_has_r:
                            cur_row = cell_row
                            row_has_r = True
                        cur_col = cell_col
                    else:
                        cur_col += 1
                        cell_row, cell_col = cur_row, cur_col
                    if cell_row > 0 and cell_col > 0:
                        min_row = cell_row if not min_row else min(min_row, cell_row)
                        min_col = cell_col if not min_col else min(min_col, cell_col)
                        max_row = max(max_row, cell_row)
                        max_col = max(max_col, cell_col)
                        if (max_row - min_row + 1) * (max_col - min_col + 1) > size:
                            sparse = True

            validator.StartElementHandler = on_start
            position = hidden_end = 0
            carry = b""
            while block := xml.read(32768):
                if b"\0" in block:
                    return True, None
                position += len(block)
                chunk = carry + block
                carry = chunk[-32:]
                if (
                    pending
                    and pending.tables
                    and pending.native_tables
                    and (
                        requires_xml_text(chunk)
                        or any(token in chunk for token in (b'"b"', b"'b'", b'"d"', b"'d'"))
                    )
                ):
                    pending.native_tables = False
                if b"hidden" in chunk:
                    hidden_end = position
                validator.Parse(block, False)
                if sparse:
                    return True, None
            validator.Parse(b"", True)
            actual_size = min(position, _MAX_GRID_CELLS)
            physical_area = (
                (max_row - min_row + 1) * (max_col - min_col + 1) if min_row and min_col else 0
            )
            if (
                max_row == 0
                or declared_area > actual_size
                or physical_area > actual_size
                or physical_area > _MAX_GRID_CELLS
            ):
                return True, None
            if pending is not None:
                pending.native_safe = True
            return False, hidden_end

        return read_xml_part(archive, target, scan)

    def _native_sample(self, handle: SourceHandle, sheet: str) -> _SheetSample:
        with calamine_sheet(handle, sheet, analyzing=True) as ws:
            merged = [
                (r1 + 1, c1 + 1, r2 + 1, c2 + 1)
                for (r1, c1), (r2, c2) in (ws.merged_cell_ranges or ())
            ]
            if ws.start is None or ws.end is None:
                return _SheetSample(
                    {"start_row": 1, "end_row": 1, "start_col": 1, "end_col": 1},
                    is_empty=True,
                    blank_rows=[1],
                    sparse_columns=[1],
                    merged=merged,
                )
            sample = _SheetSample(
                {
                    "start_row": ws.start[0] + 1,
                    "end_row": ws.end[0] + 1,
                    "start_col": ws.start[1] + 1,
                    "end_col": ws.end[1] + 1,
                },
                merged=merged,
            )
            # Calamine's iterator preserves leading empty rows, but omits
            # leading empty columns.
            sample.collect(islice(ws.iter_rows(), ws.start[0], None))
            return sample

    def _openpyxl_sample(self, handle: SourceHandle, sheet: str) -> _SheetSample:
        """Read sparse records and files the native reader cannot open."""
        with ExitStack() as resources:
            try:
                source = resources.enter_context(handle.open_backend(ooxml=True))
                workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
            except Exception as exc:
                raise StructureError(
                    f"Cannot open file for analysis: {exc}", sheet=sheet, detection_phase="open"
                ) from exc
            resources.callback(workbook.close)
            if sheet not in workbook.sheetnames:
                raise StructureError(
                    f"Sheet '{sheet}' not found", sheet=sheet, detection_phase="sheet_lookup"
                )
            try:
                return self._detect_data_region(workbook[sheet])
            except (
                FormatError,
                ParseError,
                expat.ExpatError,
                ValueError,
                IndexError,
                KeyError,
            ) as exc:
                raise StructureError(
                    f"Cannot read worksheet data: {exc}", sheet=sheet, detection_phase="data"
                ) from exc

    def _detect_data_region(self, ws: Any) -> _SheetSample:
        """Sample the physical cells only, even on a very wide sparse sheet."""
        region = {"start_row": 1, "end_row": 1, "start_col": 1, "end_col": 1}
        sample = _SheetSample(region, is_empty=True)
        tail: deque[tuple[int, dict[int, Any]]] = deque(maxlen=10)
        counts: Counter[int] = Counter()
        occupied: set[int] = set()
        with worksheet_parser(ws) as parser:
            for number, cells in parser.parse():
                values = {c["column"]: c["value"] for c in cells if c["value"] not in (None, "")}
                if not values:
                    continue
                if sample.is_empty:
                    region["start_row"] = number
                    region["start_col"] = min(values)
                    sample.is_empty = False
                region["end_row"] = number
                region["start_col"] = min(region["start_col"], min(values))
                region["end_col"] = max(region["end_col"], max(values))
                occupied.add(number)
                if number < region["start_row"] + MAX_SAMPLE_ROWS:
                    counts.update(values.keys())
                if number < region["start_row"] + 51:
                    sample.rows[number] = values
                tail.append((number, values))
            sample.merged = merged_ranges(parser)
        sample.rows.update(tail)
        start, end = region["start_row"], region["end_row"]
        blanks = _blank_row_sample(start, end) or set(range(start, end + 1))
        sample.blank_rows = sorted(blanks - occupied)
        threshold = min(MAX_SAMPLE_ROWS, end - start + 1) * 0.1
        sample.sparse_columns = [
            col
            for col in range(region["start_col"], region["end_col"] + 1)
            if counts[col] < threshold
        ]
        return sample

    def _read_layout(
        self, xml: Any, sample: _SheetSample, archive: ZipFile, hidden_end: int | None
    ) -> None:
        """Read visibility, formula markers and number styles without loading cell values."""
        start, end = sample.region["start_row"], sample.region["end_row"]
        left, right = sample.region["start_col"], sample.region["end_col"]
        sample_end = min(end, start + 50)
        row = col = 0
        has_row_r = False
        row_hidden_idx: int | None = None
        styles: dict[tuple[int, int], int] = {}
        hidden_cols: set[int] = set()
        hidden_rows: list[int] = []
        row_tags = _sheet_tags("row")
        col_tags = _sheet_tags("col")
        cell_tags = _sheet_tags("c")
        formula_tags = _sheet_tags("f")

        def start_element(tag: str, attrs: dict[str, str]) -> None:
            nonlocal row, col, has_row_r, row_hidden_idx
            if tag in row_tags:
                has_row_r = "r" in attrs
                row = int(float(attrs["r"])) if has_row_r else row + 1
                col = 0
                if attrs.get("hidden") in {"1", "true", "True"}:
                    row_hidden_idx = len(hidden_rows)
                    hidden_rows.append(row)
                else:
                    row_hidden_idx = None
            elif tag in col_tags and attrs.get("hidden") in {"1", "true", "True"}:
                hidden_cols.update(
                    range(max(1, int(attrs["min"])), min(int(attrs["max"]), MAX_COLUMN) + 1)
                )
            elif tag in cell_tags:
                if not has_row_r and "r" in attrs:
                    cell_row, col = coordinate_to_tuple(attrs["r"].upper())
                    row = cell_row
                    has_row_r = True
                    if row_hidden_idx is not None:
                        hidden_rows[row_hidden_idx] = row
                    if start <= row <= sample_end and left <= col <= left + 20 and "s" in attrs:
                        styles[row, col] = int(attrs["s"])
                elif start <= row <= sample_end:
                    col = coordinate_to_tuple(attrs["r"].upper())[1] if "r" in attrs else col + 1
                    if left <= col <= left + 20 and "s" in attrs:
                        styles[row, col] = int(attrs["s"])
            elif (
                tag in formula_tags
                and start <= row <= sample_end
                and row < start + 50
                and left <= col <= min(right, left + 9)
            ):
                sample.has_formulas = True

        parser = safe_expat_parser()
        parser.StartElementHandler = start_element
        if hidden_end is None:
            parser.ParseFile(xml)
        else:
            # An unfinished tag can span blocks. Use Expat's byte position
            # so that its row or column callback runs before disabling events.
            while row <= sample_end or parser.CurrentByteIndex < hidden_end:
                if not (block := xml.read(16384)):
                    break
                parser.Parse(block, False)
            if hidden_end:
                # Keep validating the rest of the XML without Python callbacks.
                parser.StartElementHandler = None
                parser.ParseFile(xml)
        sample.hidden_rows = hidden_rows
        sample.hidden_cols = sorted(hidden_cols)
        if styles:
            workbook = openpyxl.Workbook(write_only=True)
            apply_stylesheet(SafeZipArchive(archive), workbook)
            ws = workbook.create_sheet()
            for (row, col), index in styles.items():
                cell = ReadOnlyCell(ws, row, col, value=None, style_id=index)
                sample.formats[row, col] = cell.number_format

    def _detect_headers(
        self,
        ws: _SheetSample,
        table: TableInfo,
        merged_rows: set[int],
        header_patterns: list[str] | None = None,
    ) -> tuple[int | None, float]:
        """Detect the physical header row and confidence for one table."""
        start_row = table.start_row
        end_row = min(start_row + 15, table.end_row)
        total_cols = table.column_count
        if start_row != ws.region["start_row"] or table.end_row != ws.region["end_row"]:
            # Separate tables can have different widths. Base coverage on
            # this table's sampled rows while preserving the selection bounds.
            total_cols = max(len(ws.rows.get(row, {})) for row in range(start_row, end_row + 1))

        first_confidence = 0.0
        best_header_row = None
        best_confidence = 0.0
        best_underscore_count = 0

        for row_idx in range(start_row, end_row + 1):
            non_empty = list(ws.rows.get(row_idx, {}).values())

            if not non_empty:
                continue

            if not all(isinstance(v, str) for v in non_empty):
                continue

            coverage = len(non_empty) / total_cols
            if coverage < 0.3 and len(non_empty) <= 2:
                continue

            pattern_matches = 0
            if header_patterns:
                row_text = " ".join(non_empty)
                pattern_matches = sum(
                    1 for pattern in header_patterns if re.search(pattern, row_text, re.IGNORECASE)
                )

            # An identifier in a one-column list is indistinguishable from
            # a label. Only an explicit pattern can justify skipping records.
            if total_cols == 1 and row_idx != start_row and not pattern_matches:
                continue

            # A single title can outscore a two-column header, especially if
            # merged. Look past other titles and blanks to the first full row.
            if len(non_empty) == 1 and total_cols > 1 and not pattern_matches:
                for number in range(row_idx + 1, end_row + 1):
                    following = ws.rows.get(number, {})
                    if len(following) > 1:
                        break
                else:
                    following = {}
                if following and all(isinstance(v, str) for v in following.values()):
                    continue

            # Check for numbers in rows below (look ahead up to 3 rows)
            has_numbers_below = any(
                isinstance(value, (int, float))
                for number in range(row_idx + 1, min(row_idx + 4, table.end_row + 1))
                for value in ws.rows.get(number, {}).values()
            )

            confidence = 0.4

            # Boost for good column coverage
            if coverage >= 0.5:
                confidence += 0.2
            elif coverage >= 0.3:
                confidence += 0.1

            # Boost for numbers in data rows below
            if has_numbers_below:
                confidence += 0.2

            # Boost for header-like naming patterns (snake_case, contains common header words)
            header_like_count = 0
            for val in non_empty:
                val_str = str(val).lower()
                # The first label in a list has no neighbouring field names
                # to corroborate it. Its language and spelling are immaterial.
                if (
                    total_cols == 1
                    or re.match(r"^(?:[a-z]|\d+[a-z])[a-z0-9_]*$", val_str)
                    or re.search(
                        r"\b(id|name|date|time|code|type|status|number|amount|qty|count|total)\b",
                        val_str,
                        re.I,
                    )
                ):  # snake_case
                    header_like_count += 1

            if header_like_count > 0:
                header_ratio = header_like_count / len(non_empty)
                confidence += min(0.2, header_ratio * 0.3)

            # Boost for merged cells in header
            if row_idx in merged_rows:
                confidence += 0.05

            confidence += min(0.15, 0.05 * pattern_matches)

            if total_cols == 1 and (not header_patterns or pattern_matches):
                return row_idx, min(1.0, confidence)

            # Tiebreaker for multi-row headers: actual column-name rows
            # typically contain underscores (snake_case) while sub-category
            # rows ("Timing", "Identifiers") don't.
            underscore_count = sum(1 for v in non_empty if "_" in str(v))

            if row_idx == start_row:
                first_confidence = confidence
            if confidence > best_confidence or (
                confidence == best_confidence and underscore_count > best_underscore_count
            ):
                # Do not discard a block of records to promote its last
                # label to a header. A merged heading spans its full width.
                if (
                    row_idx == table.end_row
                    and row_idx > start_row
                    and not pattern_matches
                    and (
                        any(
                            len(ws.rows.get(n, {})) >= len(non_empty)
                            for n in range(start_row, row_idx)
                        )
                        or any(
                            start_row <= top < row_idx and right - left + 1 >= len(non_empty)
                            for top, left, _, right in ws.merged
                        )
                    )
                ):
                    # If all the rows look like labels, arbitrary text in the
                    # middle is no stronger evidence than the final label. Keep
                    # the first complete row unless a caller supplied a pattern.
                    first = ws.rows.get(start_row, {})
                    if (
                        not header_patterns
                        and len(first) >= len(non_empty)
                        and all(
                            isinstance(v, str)
                            for n in range(start_row, row_idx)
                            for v in ws.rows.get(n, {}).values()
                        )
                    ):
                        return start_row, min(1.0, first_confidence)
                    continue

                best_confidence = confidence
                best_header_row = row_idx
                best_underscore_count = underscore_count

        return best_header_row, min(1.0, best_confidence)

    def _detect_metadata_rows(
        self,
        ws: _SheetSample,
        data_region: dict[str, int],
        header_row: int | None,
    ) -> list[int]:
        """Detect metadata/title rows before the header."""
        metadata_rows = []
        header_row = header_row or data_region["start_row"]

        for row_idx in range(data_region["start_row"], header_row):
            if 1 <= len(ws.rows.get(row_idx, {})) <= 2:
                metadata_rows.append(row_idx)

        return metadata_rows

    def _detect_multiple_tables(
        self, ws: _SheetSample, header_patterns: list[str] | None
    ) -> list[TableInfo]:
        """Score headers independently inside each pair of blank-row separators."""
        region = ws.region
        start, end = region["start_row"], region["end_row"]
        separators = []
        if end - start + 1 <= MAX_ANALYSIS_ROWS:
            separators = [g for g in self._group_consecutive(ws.blank_rows) if len(g) >= 2]

        tables = []
        merged_rows = {top for top, _, _, _ in ws.merged if top in ws.rows}
        for gap in [*separators, [end + 1]]:
            if start < gap[0]:
                table = TableInfo(
                    start_row=start,
                    end_row=gap[0] - 1,
                    start_col=region["start_col"],
                    end_col=region["end_col"],
                )
                # Unseen starts retain the default first-row behavior. Never
                # infer a later table's header from a prior table or tail data.
                if start in ws.rows or ws.is_empty:
                    table.header_row, table.confidence = self._detect_headers(
                        ws, table, merged_rows, header_patterns
                    )
                    table.has_header = table.header_row is not None
                tables.append(table)
            start = gap[-1] + 1
        if not tables:
            tables.append(
                TableInfo(
                    start_row=region["start_row"],
                    end_row=region["end_row"],
                    start_col=region["start_col"],
                    end_col=region["end_col"],
                )
            )
        return tables

    def _group_consecutive(self, numbers: list[int]) -> list[list[int]]:
        """Group consecutive numbers."""
        if not numbers:
            return []

        groups = []
        current_group = [numbers[0]]

        for num in numbers[1:]:
            if num == current_group[-1] + 1:
                current_group.append(num)
            else:
                groups.append(current_group)
                current_group = [num]

        groups.append(current_group)
        return groups

    def _check_merged_in_headers(
        self,
        merged_ranges: list,
        header_row: int | None,
    ) -> bool:
        """Check if any merged cells are in header rows."""
        if header_row is None:
            return False

        return any(mr[0] <= header_row <= mr[2] for mr in merged_ranges)

    def _check_merged_in_data(
        self,
        merged_ranges: list,
        header_row: int | None,
    ) -> bool:
        """Check if any merged cells are in data rows."""
        return any(mr[0] > (header_row or 0) for mr in merged_ranges)

    def _table_to_dict(self, table: TableInfo) -> dict:
        """Convert TableInfo to dictionary."""
        return {
            "start_row": table.start_row,
            "end_row": table.end_row,
            "start_col": table.start_col,
            "end_col": table.end_col,
            "has_header": table.has_header,
            "header_row": table.header_row,
            "confidence": table.confidence,
        }

    def _suggest_skip_footer(self, ws: _SheetSample, data_region: dict[str, int]) -> int:
        """Suggest number of footer rows to skip.

        Only strips rows that are clearly footer metadata (attribution, notes,
        generation info). Does NOT strip "Total" or "Grand Total" rows since
        those often contain legitimate summary data that users expect to see.
        Scans past blank rows to catch footers separated by gaps.
        """
        import re

        footer_patterns = [
            re.compile(r"\bprepared\s+by\b", re.I),
            re.compile(r"\bnotes?\s*:", re.I),
            re.compile(r"\bgenerated\s+(on|at|by)\b", re.I),
            re.compile(r"\breport\s+generated\b", re.I),
            re.compile(r"\bsource\s*:", re.I),
            re.compile(r"\bdisclaimer\b", re.I),
            re.compile(r"\bconfidential\b", re.I),
            re.compile(r"\bvalues\s+subject\s+to\b", re.I),
        ]

        skip = 0
        blank_streak = 0

        for row_idx in range(data_region["end_row"], max(1, data_region["end_row"] - 10), -1):
            row_values = [str(v) for v in ws.rows.get(row_idx, {}).values()]

            if not row_values:
                blank_streak += 1
                if blank_streak <= 3:
                    skip += 1
                    continue
                break

            row_text = " ".join(row_values)
            if any(p.search(row_text) for p in footer_patterns):
                skip += 1
                blank_streak = 0
            else:
                break

        return skip
