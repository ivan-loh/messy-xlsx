"""Header detection for already-parsed tabular data."""

import re
from collections.abc import Iterable

import pandas as pd

_PIVOT_AGGREGATES = ("count of ", "sum of ", "average of ")

METADATA_PATTERNS = [
    re.compile(r"printed\s*(date|on|by)", re.I),
    re.compile(r"page\s*[-:]?\s*\d+\s*(of|/)\s*\d+", re.I),
    re.compile(r"generated\s*(on|by|at)", re.I),
    re.compile(r"report\s*(date|name|title)", re.I),
    re.compile(r"^(as\s+of|date|run\s+date)\s*:", re.I),
]


def detect_header_row(df: pd.DataFrame, max_scan_rows: int = 10) -> int:
    """Return the zero-based header row for a raw DataFrame."""
    for row_idx in range(min(max_scan_rows, len(df))):
        row_values = df.iloc[row_idx].dropna().astype(str).tolist()
        if not row_values:
            continue
        if any(pattern.search(value) for value in row_values for pattern in METADATA_PATTERNS):
            continue
        if len(row_values) < 2:
            continue
        if any(re.match(r"^\d{4}-\d{2}-\d{2}", value) for value in row_values):
            continue
        if any(re.fullmatch(r"[\d,.]+", value) for value in row_values):
            continue
        return row_idx
    return 0


def looks_like_pivot(
    rows: Iterable[Iterable[object]], header_index: int, *, linked: bool = False
) -> bool:
    """Look for pivot headings, allowing for stacked headers and report banners."""
    aggregate_header = False
    previous_aggregates = 0
    for index, row in enumerate(rows):
        axis = total = False
        aggregates = occupied = 0
        for value in row:
            if not isinstance(value, str):
                occupied += index == header_index - 1 and not pd.isna(value)
                continue
            label = value.strip().casefold()
            occupied += bool(label)
            axis |= label in ("row labels", "column labels")
            aggregates += label.startswith(_PIVOT_AGGREGATES)
            total |= label == "grand total"

        # A linked pivot can follow a report title or filters. Without that
        # evidence, an isolated mention in a detail record is insufficient.
        if axis and (linked or index == header_index):
            return True
        if axis and index == header_index - 1 and occupied == 1:
            return True
        # Pasted pivots can lose their relationships. A band of measures
        # immediately above the axes is still evidence of a stacked header.
        if axis and previous_aggregates >= 2 and index <= header_index + 2:
            return True
        if total and aggregate_header:
            return True
        if linked or index == header_index:
            aggregate_header |= aggregates > 0
        previous_aggregates = aggregates
    return False
