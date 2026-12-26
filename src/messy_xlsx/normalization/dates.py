"""Date normalization for DataFrame columns."""

# ============================================================================
# Imports
# ============================================================================

import re
from decimal import Decimal

import numpy as np
import pandas as pd

from messy_xlsx.normalization._sample import (
    coerce_string_view,
    is_text_like_dtype,
    non_null_sample,
    non_null_text,
    safe_is_object_dtype,
)
from messy_xlsx.normalization.missing_values import DEFAULT_MISSING_VALUES

# ============================================================================
# Config
# ============================================================================

EXCEL_EPOCH = "1899-12-30"
EXCEL_DATE_MIN = 1
_UNHINTED_EXCEL_DATE_MIN = 18264  # 1950-01-01; avoids converting years/counts without explicit hint
EXCEL_DATE_MAX = 60000
DOTTED_DATE = re.compile(r"\d{1,2}\.\d{1,2}\.\d{4}")
_YEAR = re.compile(r"(?<![-+\d])(?:18|19|20|21)\d{2}(?!\d)")
_DATE_SEPARATOR = re.compile(r"[-./,]|\s.*\s", re.DOTALL)
_NUMERIC_LIKE = re.compile(r"^[+-]?[\d,.\s]+%?$")
_TIME_ONLY = re.compile(
    r"^\s*\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d+)?)?\s*(?:[AaPp][Mm])?\s*(?:[Zz]|[+-]\d{2}:?\d{2})?\s*$"
)
_THREE_PART_DATE = re.compile(
    r"\b(?:\d{1,4}[-/.]\d{1,2}[-/.]\d{2,4}|\d{1,2}[-\s][A-Za-z]{3,9}[-\s,]\s*\d{2,4}"
    r"|[A-Za-z]{3,9}[-\s]\d{1,2}[,\s-]+\d{2,4})\b"
)
_RELATIVE_DATE_WORDS = frozenset({"today", "now", "yesterday", "tomorrow"})

_CAMEL_BOUNDARY = re.compile(r"(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])")
_TRAILING_PARENS = re.compile(r"\s*\([^)]*\)\s*$")
_TRAILING_DIGITS = re.compile(r"(?<=[a-zA-Z])(?=\d+$)")

# Head-noun and compound-phrase classification for date column names.
_UNCONDITIONAL_DATE_HEADS = frozenset(
    {
        "date",
        "dates",
        "datetime",
        "datetimes",
        "timestamp",
        "timestamps",
        "ts",
        "dob",
        "birthdate",
        "birthday",
        "when",
        "expiration",
        "expiry",
        "period",
    }
)
_AMBIGUOUS_DATE_HEADS = frozenset(
    {
        "created",
        "updated",
        "modified",
        "born",
        "expired",
        "due",
        "start",
        "started",
        "end",
        "ended",
    }
)
_METRIC_OR_BOOL_PREFIXES = frozenset(
    {
        "amount",
        "amt",
        "balance",
        "bal",
        "total",
        "sum",
        "net",
        "gross",
        "fee",
        "tax",
        "price",
        "cost",
        "value",
        "val",
        "rate",
        "pct",
        "percent",
        "qty",
        "quantity",
        "count",
        "cnt",
        "num",
        "number",
        "score",
        "odometer",
        "meter",
        "miles",
        "mileage",
        "km",
        "is",
        "has",
        "was",
        "flag",
    }
)
_NON_DATE_QUALIFIED_PREFIXES = frozenset(
    {
        "price",
        "rate",
        "value",
        "val",
        "balance",
        "amount",
        "amt",
        "cost",
        "fee",
        "qty",
        "quantity",
        "units",
        "hand",
        "based",
        "depends",
        "stock",
        "inventory",
        "tax",
        "discount",
        "margin",
        "weight",
    }
)
_DURATION_PREFIXES = frozenset(
    {
        "lead",
        "cycle",
        "wait",
        "waiting",
        "processing",
        "process",
        "setup",
        "turnaround",
        "response",
        "delivery",
        "transit",
        "elapsed",
        "hold",
        "holding",
        "prep",
        "travel",
        "work",
        "working",
        "total",
        "avg",
        "average",
        "mean",
        "max",
        "min",
        "run",
        "up",
        "down",
        "over",
        "idle",
        "service",
        "queue",
        "handle",
        "handling",
        "cpu",
        "query",
        "changeover",
        "flight",
        "build",
        "load",
        "exec",
        "execution",
        "compile",
        "render",
        "fetch",
        "sync",
        "boot",
        "dwell",
        "lag",
        "delay",
        "takt",
    }
)
_DURATION_SINGLE_TOKENS = frozenset({"downtime", "overtime", "runtime", "uptime", "leadtime"})
_NON_DATE_HEAD_TOKENS = frozenset(
    {
        "year",
        "years",
        "month",
        "months",
        "day",
        "days",
        "count",
        "cnt",
        "total",
        "sum",
        "qty",
        "quantity",
        "amount",
        "amt",
        "number",
        "num",
        "no",
        "id",
        "ids",
        "code",
        "unique",
        "transactions",
        "transaction",
        "customers",
        "customer",
        "users",
        "user",
        "orders",
        "order",
        "items",
        "item",
        "units",
        "unit",
        "price",
        "cost",
        "revenue",
        "sales",
        "score",
        "rating",
        "rank",
        "index",
        "age",
        "size",
        "length",
        "width",
        "height",
        "weight",
        "percent",
        "pct",
        "rate",
        "ratio",
        "duration",
        "hours",
        "minutes",
        "seconds",
        "by",
        "type",
        "status",
        "name",
        "flag",
    }
)

# Common date formats to try (ordered by likelihood)
_COMMON_DATE_FORMATS = [
    "%Y-%m-%d",  # 2024-01-15
    "%d/%m/%Y",  # 15/01/2024
    "%m/%d/%Y",  # 01/15/2024
    "%Y/%m/%d",  # 2024/01/15
    "%d-%m-%Y",  # 15-01-2024
    "%m-%d-%Y",  # 01-15-2024
    "%d.%m.%Y",  # 15.01.2024
    "%Y-%m-%d %H:%M:%S",  # 2024-01-15 10:30:00
    "%d/%m/%Y %H:%M:%S",  # 15/01/2024 10:30:00
    "%m/%d/%Y %H:%M:%S",  # 01/15/2024 10:30:00
    "%Y-%m-%dT%H:%M:%S",  # 2024-01-15T10:30:00 (ISO)
    "%B %d, %Y",  # January 15, 2024
    "%b %d, %Y",  # Jan 15, 2024
    "%d %B %Y",  # 15 January 2024
    "%d %b %Y",  # 15 Jan 2024
]


def _tokenize_column_name(col_name: str) -> list[str]:
    """Split snake_case, kebab-case, spaces, and camelCase into lowercase tokens."""
    stripped = _TRAILING_PARENS.sub("", col_name.strip())
    expanded = _CAMEL_BOUNDARY.sub(" ", stripped)
    expanded = _TRAILING_DIGITS.sub(" ", expanded)
    tokens = [part.lower() for part in re.split(r"[^a-zA-Z0-9]+", expanded) if part]
    while len(tokens) > 1 and tokens[-1].isdigit():
        tokens.pop()
    return tokens


def is_date_column_name(col_name: str) -> bool:
    """Determine if a column name refers to a date/timestamp using head-noun precedence."""
    tokens = _tokenize_column_name(col_name)
    if not tokens:
        return False
    head = tokens[-1]
    if head in _NON_DATE_HEAD_TOKENS or head in _DURATION_SINGLE_TOKENS:
        return False
    if head in _UNCONDITIONAL_DATE_HEADS:
        return True
    if head in _AMBIGUOUS_DATE_HEADS:
        return not any(tok in _METRIC_OR_BOOL_PREFIXES for tok in tokens[:-1])
    if head == "time":
        return not (len(tokens) >= 2 and tokens[-2] in _DURATION_PREFIXES)
    if head in ("at", "on"):
        return len(tokens) >= 2 and tokens[-2] not in _NON_DATE_QUALIFIED_PREFIXES
    return tokens[0] in ("date", "datetime", "timestamp") and head not in (
        "diff",
        "format",
        "range",
        "part",
        "str",
        "string",
        "text",
    )


def is_non_date_column_name(col_name: str) -> bool:
    """Return True if column name clearly denotes a non-date metric, ID, or duration."""
    tokens = _tokenize_column_name(col_name)
    if not tokens or is_date_column_name(col_name):
        return False
    return (
        tokens[-1] in _NON_DATE_HEAD_TOKENS
        or tokens[-1] in _DURATION_SINGLE_TOKENS
        or (tokens[-1] == "time" and len(tokens) >= 2 and tokens[-2] in _DURATION_PREFIXES)
    )


def _is_safe_mixed_date_token(value: str) -> bool:
    """Reject time-only tokens, relative words, and yearless partial dates like 'Jan-24'."""
    s = value.strip()
    if not s:
        return True
    if _TIME_ONLY.match(s) or s.lower() in _RELATIVE_DATE_WORDS:
        return False
    return bool(_YEAR.search(s) or _THREE_PART_DATE.search(s))


# ============================================================================
# Core
# ============================================================================


class DateNormalizer:
    """Normalize dates with multiple format support."""

    def __init__(self, missing_values: list[str] | None = None):
        tokens = DEFAULT_MISSING_VALUES if missing_values is None else missing_values
        self._missing = {"", *tokens}

    def normalize(
        self,
        df: pd.DataFrame,
        semantic_hints: dict[str, str] | None = None,
        *,
        _explicit_hints: bool = True,
    ) -> pd.DataFrame:
        """Normalize dates in DataFrame."""
        df = df.copy(deep=False)
        semantic_hints = semantic_hints or {}

        for idx, (col, dtype) in enumerate(df.dtypes.items()):
            hint = semantic_hints.get(col, "").upper()
            if any(
                t in hint
                for t in ("DECIMAL", "NUMERIC", "INTEGER", "FLOAT", "CHAR", "TEXT", "STRING")
            ):
                continue

            is_date_hint = "TIMESTAMP" in hint or "DATE" in hint
            if is_text_like_dtype(dtype) or safe_is_object_dtype(dtype):
                series = coerce_string_view(df.iloc[:, idx])
                if series is not df.iloc[:, idx]:
                    df.isetitem(idx, series)
                date_format = self._text_date_format(series, str(col), hint=hint)
                if date_format:
                    converted = self._convert_text_dates(series, date_format)
                    if not self._loses_values(series, converted) and (
                        date_format != "mixed"
                        or not self._has_unsafe_mixed_parse(series, converted)
                    ):
                        df.isetitem(idx, converted)
            elif pd.api.types.is_numeric_dtype(dtype) and (
                is_date_hint or self._column_name_suggests_date(str(col))
            ):
                series = df.iloc[:, idx]
                min_serial = (
                    EXCEL_DATE_MIN
                    if (is_date_hint and _explicit_hints)
                    else _UNHINTED_EXCEL_DATE_MIN
                )
                if self._is_numeric_date_candidate(series, min_serial=min_serial):
                    converted = self._convert_excel_dates(series)
                    if not self._loses_values(series, converted):
                        df.isetitem(idx, converted)

        return df

    def _loses_values(self, original: pd.Series, converted: pd.Series) -> bool:
        """A matching sample cannot justify silently dropping later non-date values."""
        invalid = converted.isna() & original.notna()
        if not invalid.any():
            return False
        tokens = original[invalid].astype(str).str.strip()
        return not tokens.isin(self._missing).all()

    def _has_unsafe_mixed_parse(self, original: pd.Series, converted: pd.Series) -> bool:
        """Reject full-column mixed parses that fabricated year 0001 or stamped date.today()."""
        mask = original.notna() & converted.notna()
        if not mask.any():
            return False
        raw = original[mask].astype(str)
        if not all(_is_safe_mixed_date_token(val) for val in raw):
            return True
        parsed = converted[mask]
        if pd.api.types.is_datetime64_any_dtype(parsed):
            year_one = parsed.dt.year == 1
            if year_one.any() and not raw[year_one].str.contains("0001", regex=False).all():
                return True
        return False

    def _column_name_suggests_date(self, col_name: str) -> bool:
        """Check if column name suggests it contains dates."""
        return is_date_column_name(col_name)

    def _is_numeric_date_candidate(
        self, series: pd.Series, *, min_serial: int = _UNHINTED_EXCEL_DATE_MIN
    ) -> bool:
        """Check if column could be Excel serial dates (numeric check only)."""
        if is_text_like_dtype(series.dtype):
            return False
        if (
            not pd.api.types.is_numeric_dtype(series)
            or pd.api.types.is_bool_dtype(series)
            or pd.api.types.is_complex_dtype(series)
        ):
            return False

        sample = series.dropna()
        if len(sample) == 0:
            return False

        in_range = (sample >= min_serial) & (sample <= EXCEL_DATE_MAX)
        if pd.api.types.is_integer_dtype(sample.dtype):
            return bool(in_range.all())
        if isinstance(sample.dtype, pd.ArrowDtype):
            as_float = sample.to_numpy(dtype=float)
            return bool(in_range.all() and (as_float % 1 == 0).all())
        is_integer = sample % 1 == 0
        return bool((in_range & is_integer).all())

    def _looks_like_text_dates(self, series: pd.Series, col_name: str = "", hint: str = "") -> bool:
        """Check if column contains text dates."""
        return self._text_date_format(series, col_name, hint=hint) is not None

    def _extract_text_sample(self, series: pd.Series) -> list[str] | None:
        """Return up to 20 non-null string samples unless the series is numeric."""
        if is_text_like_dtype(series.dtype):
            return non_null_text(series, 20) or None
        if not safe_is_object_dtype(series.dtype):
            return None
        sample = non_null_sample(series, 20)
        numeric_count = sum(
            1
            for v in sample
            if isinstance(v, (int, float, Decimal, np.integer, np.floating))
            and not isinstance(v, bool)
        )
        if numeric_count > len(sample) * 0.5:
            return None
        return sample.astype(str).tolist() or None

    def _can_use_mixed_format(self, str_sample: list[str], col_name: str, hint: str) -> bool:
        """Return True when mixed-format parsing is permitted and safe on the sample."""
        hint_upper = hint.upper()
        if not (
            "DATE" in hint_upper
            or "TIMESTAMP" in hint_upper
            or self._column_name_suggests_date(col_name)
        ):
            return False
        non_missing = [v for v in str_sample if v.strip() not in self._missing]
        if not non_missing or not all(_is_safe_mixed_date_token(v) for v in non_missing):
            return False
        try:
            parsed = pd.to_datetime(str_sample, errors="coerce", format="mixed")
        except Exception:
            return False
        if parsed.notna().sum() <= len(str_sample) * 0.5:
            return False
        return not any(
            ts.year == 1 and "0001" not in raw
            for raw, ts in zip(str_sample, parsed, strict=True)
            if pd.notna(ts)
        )

    def _text_date_format(self, series: pd.Series, col_name: str, hint: str = "") -> str | None:
        """Find the date format once for both detection and conversion."""
        str_sample = self._extract_text_sample(series)
        if not str_sample:
            return None

        numeric_str_count = sum(
            1
            for v in str_sample
            if _NUMERIC_LIKE.match(v.strip()) and not DOTTED_DATE.fullmatch(v.strip())
        )
        if numeric_str_count > len(str_sample) * 0.5:
            return None

        detected_format = self._detect_date_format(str_sample)
        if detected_format:
            return detected_format
        return "mixed" if self._can_use_mixed_format(str_sample, col_name, hint) else None

    def _column_name_suggests_non_date(self, col_name: str) -> bool:
        """Check if column name suggests it does NOT contain dates."""
        return is_non_date_column_name(col_name)

    def _detect_date_format(self, sample: pd.Series | list[str]) -> str | None:
        """Try to detect a consistent date format from sample."""
        possible = sum(1 for v in sample if _YEAR.search(str(v)) and _DATE_SEPARATOR.search(str(v)))
        if possible <= len(sample) * 0.8:
            return None
        for fmt in _COMMON_DATE_FORMATS:
            try:
                parsed = pd.to_datetime(sample, format=fmt, errors="coerce")
                if parsed.notna().sum() > len(sample) * 0.8:
                    return fmt
            except Exception:
                continue
        return None

    def _convert_excel_dates(self, series: pd.Series) -> pd.Series:
        """Convert Excel serial dates to datetime."""
        try:
            return pd.to_datetime(
                series,
                unit="D",
                origin=EXCEL_EPOCH,
                errors="coerce",
            )
        except Exception:
            return series

    def _convert_text_dates(
        self, series: pd.Series, detected_format: str | None = None
    ) -> pd.Series:
        """Convert text dates to datetime."""
        series = coerce_string_view(series)
        if not detected_format:
            sample = non_null_sample(series, 20).astype(str)
            detected_format = self._detect_date_format(sample)

        if detected_format:
            try:
                return pd.to_datetime(series, format=detected_format, errors="coerce")
            except Exception:
                pass

        try:
            return pd.to_datetime(series, errors="coerce", format="mixed")
        except Exception:
            return series
