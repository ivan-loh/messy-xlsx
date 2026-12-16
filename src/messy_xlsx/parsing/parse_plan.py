"""Pure compilation of sheet configuration into an immutable parse plan.

This module deliberately contains no source, workbook, worksheet, or DataFrame
access.  It resolves configuration and optional structure evidence into stable
projections consumed by the existing parsing and normalization layers.
"""

from __future__ import annotations

from bisect import bisect_right
from dataclasses import dataclass, replace
from typing import Any, Final

from messy_xlsx.enums import (
    FormatType,
    HeaderDetectionMode,
    HeaderFallback,
    MergeStrategy,
)
from messy_xlsx.exceptions import StructureError
from messy_xlsx.models import SheetConfig, StructureInfo, TableInfo
from messy_xlsx.parsing.base_handler import HiddenDimensions, ParseOptions

_STRUCTURE_FORMATS: Final = frozenset({"xlsx", "xlsm", "xltx", "xltm"})
_TEXT_FORMATS: Final = frozenset({"csv", "tsv", "txt"})

_COMMA_DECIMAL_DOT_THOUSANDS: Final = frozenset(
    {
        "de",
        "nl",
        "it",
        "es",
        "pt",
        "el",
        "tr",
        "id",
    }
)
_COMMA_DECIMAL_SPACE_THOUSANDS: Final = frozenset(
    {
        "fr",
        "sv",
        "nb",
        "nn",
        "fi",
        "pl",
        "cs",
        "sk",
        "hu",
        "ro",
        "bg",
        "hr",
        "sl",
        "sr",
        "da",
        "ru",
        "uk",
    }
)


@dataclass(frozen=True, slots=True)
class ParsePlan:
    """Frozen internal decisions for one sheet parse.

    Configuration containers are projected to tuples. Arbitrary condition
    payload objects retain their identity so comparison behavior is unchanged.
    """

    # Projection for format handlers.
    skip_rows: int
    header_rows: int
    skip_footer: int
    merge_strategy: MergeStrategy | str
    ignore_hidden: bool
    cell_range: str | None
    data_only: bool
    auto_detect_header: bool

    # Projection for normalization.
    normalize: bool
    decimal_separator: str | None
    thousands_separator: str | None
    use_extended_missing_list: bool
    preserve_types: bool
    type_hints: tuple[tuple[str, str], ...]
    skip_normalization_steps: tuple[str, ...]

    # Projection for post-processing.
    sanitize_column_names: bool
    column_renames: tuple[tuple[str, str], ...]
    drop_regex: str | None
    drop_conditions: tuple[tuple[Any, Any], ...]
    hidden_dimensions: HiddenDimensions | None = None
    max_rows: int | None = None
    infer_column_locale: bool = False

    def to_parse_options(self) -> ParseOptions:
        """Return a fresh mutable projection for the existing handler API."""
        text_columns = tuple(
            name
            for name, hint in self.type_hints
            if any(token in hint.upper() for token in ("CHAR", "TEXT", "STRING"))
        )
        return ParseOptions(
            skip_rows=self.skip_rows,
            header_rows=self.header_rows,
            skip_footer=self.skip_footer,
            max_rows=self.max_rows,
            merge_strategy=self.merge_strategy,
            ignore_hidden=self.ignore_hidden,
            _hidden_dimensions=self.hidden_dimensions,
            cell_range=self.cell_range,
            data_only=self.data_only,
            auto_detect_header=self.auto_detect_header,
            infer_csv_numbers="numbers" not in self.skip_normalization_steps,
            _csv_grouped_dots=self.normalize
            and self.thousands_separator == "."
            and "numbers" not in self.skip_normalization_steps,
            csv_text_columns=text_columns,
            _csv_hint_names=tuple(name for name, _ in self.type_hints) if text_columns else (),
        )


def requires_structure_analysis(
    config: SheetConfig,
    format_type: FormatType | str,
) -> bool:
    """Return whether current behavior requires OOXML structure evidence."""
    return config.auto_detect and format_type in _STRUCTURE_FORMATS


def compile_parse_plan(
    config: SheetConfig,
    structure: StructureInfo | None,
    format_type: FormatType | str,
    *,
    detected_locale: str | None = None,
) -> ParsePlan:
    """Compile configuration and optional structure evidence without mutation or I/O."""
    use_structure = requires_structure_analysis(config, format_type)
    if use_structure and structure is None:
        raise ValueError("StructureInfo is required for auto-detected OOXML parsing")

    active_structure = structure if use_structure else None

    skip_rows = config.skip_rows
    header_rows = config.header_rows
    skip_footer = config.skip_footer
    merge_strategy = config.merge_strategy
    ignore_hidden = not config.include_hidden
    hidden_dimensions = None
    if active_structure is not None:
        skip_rows, header_rows = _resolve_header_rows(config, active_structure)
        skip_footer = _resolve_skip_footer(config, active_structure)
        detected_locale = active_structure.detected_locale

        if not active_structure.merged_ranges:
            merge_strategy = "skip"
        if not active_structure.hidden_rows and not active_structure.hidden_columns:
            ignore_hidden = False
        elif ignore_hidden and config.evaluate_formulas and not config.cell_range:
            hidden_dimensions = (
                tuple(active_structure.hidden_rows),
                tuple(active_structure.hidden_columns),
            )

    decimal_separator, thousands_separator = _resolve_separators(
        config, config.locale or detected_locale
    )

    skipped_steps: list[str] = []
    if not config.normalize_whitespace:
        skipped_steps.append("whitespace")
    if not config.normalize_numbers:
        skipped_steps.append("numbers")
    if not config.normalize_dates:
        skipped_steps.append("dates")
    if not config.ensure_type_consistency:
        skipped_steps.append("type_coercion")

    return ParsePlan(
        skip_rows=skip_rows,
        header_rows=header_rows,
        skip_footer=skip_footer,
        merge_strategy=merge_strategy,
        ignore_hidden=ignore_hidden,
        hidden_dimensions=hidden_dimensions,
        cell_range=config.cell_range,
        data_only=config.evaluate_formulas,
        auto_detect_header=config.auto_detect and format_type in _TEXT_FORMATS,
        normalize=config.normalize,
        decimal_separator=decimal_separator,
        thousands_separator=thousands_separator,
        infer_column_locale=bool(detected_locale)
        and not config.locale
        and config.decimal_separator is None
        and config.thousands_separator is None,
        use_extended_missing_list=config.use_extended_missing_list,
        preserve_types=config.preserve_types,
        type_hints=tuple(config.type_hints.items()),
        skip_normalization_steps=tuple(skipped_steps),
        sanitize_column_names=config.sanitize_column_names,
        column_renames=tuple(config.column_renames.items()),
        drop_regex=config.drop_regex,
        drop_conditions=tuple(
            (
                condition.get("column"),
                condition.get("value"),
            )
            for condition in config.drop_conditions
        ),
    )


def resolve_table_config(
    config: SheetConfig, structure: StructureInfo, table: TableInfo
) -> SheetConfig:
    """Turn a table-local header decision into a physical range exactly once."""
    skip, headers = config.skip_rows, config.header_rows
    hidden = []
    if not config.include_hidden:
        hidden = sorted(
            row - table.start_row + 1
            for row in structure.hidden_rows
            if table.start_row <= row <= table.end_row
        )
    if config.auto_detect:
        # Resolve both manual and detected offsets in visible rows, just as
        # for a whole sheet. All coordinates are relative to the table here.
        local = replace(
            structure,
            data_start_row=1,
            header_row=table.header_row - table.start_row + 1 if table.header_row else None,
            header_rows_count=int(table.has_header),
            header_confidence=table.confidence,
            hidden_rows=hidden,
        )
        skip, headers = _resolve_header_rows(config, local)

    # The range is selected before the reader filters hidden rows. Each
    # hidden row encountered while skipping extends the physical offset.
    for row in hidden:
        if row > skip:
            break
        skip += 1
    bounds = replace(table, start_row=table.start_row + skip)
    if bounds.start_row > bounds.end_row:
        raise StructureError("No rows remain in the selected table", detection_phase="header")
    return replace(
        config,
        cell_range=bounds.to_range_string(),
        skip_rows=0,
        header_rows=headers,
        header_detection_mode=HeaderDetectionMode.MANUAL,
        auto_detect=False,
    )


def _resolve_header_rows(
    config: SheetConfig,
    structure: StructureInfo,
) -> tuple[int, int]:
    """Resolve row offsets while preserving existing header-mode semantics."""
    skip_rows = config.skip_rows
    header_rows = config.header_rows
    header_is_usable = (
        structure.header_row is not None
        and structure.header_confidence >= config.header_confidence_threshold
    )

    if config.header_detection_mode == HeaderDetectionMode.AUTO:
        if header_is_usable:
            skip_rows, header_rows = _detected_header_rows(config, structure)
        elif config.header_fallback == HeaderFallback.FIRST_ROW:
            skip_rows = 0
            header_rows = 1
        elif config.header_fallback == HeaderFallback.NONE:
            header_rows = 0
        elif config.header_fallback == HeaderFallback.ERROR:
            raise StructureError(
                f"No header detected with sufficient confidence "
                f"(found: {structure.header_confidence:.2f}, "
                f"required: {config.header_confidence_threshold:.2f})"
            )
    elif config.header_detection_mode == HeaderDetectionMode.SMART and config.skip_rows == 0:
        if header_is_usable:
            skip_rows, header_rows = _detected_header_rows(config, structure)
        elif not config.cell_range and config.header_rows == 1 and not structure.is_empty:
            # A list with no label and a hidden first heading both need
            # generated names. Consuming a visible row would lose a record.
            unlabelled_list = (
                structure.data_start_col == structure.data_end_col
                and structure.header_row is None
                and not structure.header_rows_count
            )
            hidden_label = (
                not config.include_hidden
                and structure.header_row == structure.data_start_row
                and structure.header_row in structure.hidden_rows
            )
            if unlabelled_list or hidden_label:
                skip_rows = _visible_before(config, structure, structure.data_start_row)
                header_rows = 0

    return skip_rows, header_rows


def _visible_before(config: SheetConfig, structure: StructureInfo, first_row: int) -> int:
    """Count the rows reaching the reader before a one-based physical row."""
    offset = first_row - 1
    if not config.include_hidden:
        offset -= sum(row < first_row for row in structure.hidden_rows)
    return max(0, offset)


def _detected_header_rows(
    config: SheetConfig,
    structure: StructureInfo,
) -> tuple[int, int]:
    """Convert a detected one-based header into handler row offsets."""
    if structure.header_row is None:
        raise ValueError("A detected header row is required")

    skip_rows = _visible_before(config, structure, structure.header_row)
    headers = structure.header_rows_count
    if structure.hidden_rows and not config.include_hidden and not config.cell_range:
        # The reader filters visibility before consuming labels. A hidden
        # heading must not turn the next visible record into a header.
        headers -= sum(
            structure.header_row <= row < structure.header_row + headers
            for row in structure.hidden_rows
        )

    return skip_rows, headers


def _resolve_skip_footer(config: SheetConfig, structure: StructureInfo) -> int:
    """Resolve footer trimming with caller and detected-table precedence."""
    skip_footer = structure.suggested_skip_footer
    if config.skip_footer > 0:
        return config.skip_footer

    # A caller-selected range already constrains the parse. Sheet-global
    # detected footer evidence cannot be mapped safely into that local range.
    if config.cell_range:
        return 0

    if structure.num_tables > 1 and structure.table_ranges:
        first_table_end = structure.table_ranges[0]["end_row"]
        skip_footer = max(skip_footer, structure.data_end_row - first_table_end)

    # The reader filters visibility before applying a footer count. Both
    # ordinary footers and table boundaries are physical worksheet positions.
    if skip_footer and not config.include_hidden:
        last = structure.data_end_row
        skip_footer -= sum(last - skip_footer < row <= last for row in structure.hidden_rows)
    return max(0, skip_footer)


def resolve_empty_selection(
    config: SheetConfig, structure: StructureInfo | None, plan: ParsePlan
) -> tuple[ParsePlan, ParsePlan | None]:
    """Select the initial read and at most one fallback for an empty result."""
    if structure is None or not plan.skip_footer or config.skip_footer or config.cell_range:
        return plan, None

    # A title or a header separated from its records by two blank rows
    # can look like a complete table. A later section with its own confident
    # labels takes precedence over joining unrelated sections.
    hidden = sorted(structure.hidden_rows) if not config.include_hidden else []

    def visible_through(row: int) -> int:
        return row - bisect_right(hidden, row)

    allow_header = (
        config.header_detection_mode != HeaderDetectionMode.MANUAL
        and not config.skip_rows
        and config.header_rows == 1
    )
    last = visible_through(structure.data_end_row)
    cutoff = last - plan.skip_footer
    body_end = visible_through(structure.data_end_row - structure.suggested_skip_footer)
    fallback = replace(plan, skip_footer=0)
    for table in structure.table_ranges:
        end = visible_through(table["end_row"])
        before = visible_through(table["start_row"] - 1)
        if end <= max(cutoff, before):
            continue
        skip = plan.skip_rows
        headers = plan.header_rows
        header = table.get("header_row")
        if (
            allow_header
            and header
            and table.get("confidence", 0) >= config.header_confidence_threshold
        ):
            skip = visible_through(header - 1)
            headers = visible_through(header) - skip
        if end <= skip + headers:
            continue
        # Keep a genuine trailing footer when it still leaves records.
        if body_end > max(before, cutoff, skip + headers):
            end = min(end, body_end)
        fallback = replace(plan, skip_rows=skip, header_rows=headers, skip_footer=last - end)
        break

    # Skip a predictably empty read. A retry is only needed if normalization
    # removes the apparent records (for example, rows of missing markers).
    if cutoff <= plan.skip_rows + plan.header_rows:
        return _bound_inferred_footer(fallback, last), None
    return _bound_inferred_footer(plan, last), _bound_inferred_footer(fallback, last)


def _bound_inferred_footer(selection: ParsePlan, last: int) -> ParsePlan:
    # An inferred cutoff is an absolute position in the visible rows.
    # A merge or formatting below the last value can extend the reader's
    # buffer, so subtracting a footer count from its length is unreliable.
    if not selection.skip_footer:
        return selection
    stop = last - selection.skip_footer
    size = max(0, stop - selection.skip_rows - selection.header_rows)
    return replace(selection, skip_footer=0, max_rows=size)


def _resolve_separators(
    config: SheetConfig,
    locale: str | None,
) -> tuple[str | None, str | None]:
    """Resolve explicit or locale-derived number separators."""
    decimal_separator = config.decimal_separator
    thousands_separator = config.thousands_separator
    if decimal_separator is None and thousands_separator is None and locale and locale != "auto":
        return _locale_to_separators(locale)
    return decimal_separator, thousands_separator


def _locale_to_separators(locale: str) -> tuple[str, str]:
    """Convert an existing locale convention to number separators."""
    lang = locale.split("_")[0].lower()
    country = locale.split("_")[1].upper() if "_" in locale else ""

    if lang == "de" and country == "CH":
        return ".", "'"
    if lang in _COMMA_DECIMAL_DOT_THOUSANDS:
        return ",", "."
    if lang in _COMMA_DECIMAL_SPACE_THOUSANDS:
        return ",", " "
    return ".", ","
