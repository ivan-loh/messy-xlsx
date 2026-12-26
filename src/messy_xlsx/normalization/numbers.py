"""Locale-aware number normalization."""

# ============================================================================
# Imports
# ============================================================================

import re
from decimal import Decimal

import numpy as np
import pandas as pd
import pyarrow as pa

from messy_xlsx.normalization._columns import identifier_column
from messy_xlsx.normalization._sample import (
    is_text_like_dtype,
    non_null_text,
    safe_is_object_dtype,
    transform_strings,
)
from messy_xlsx.normalization.dates import DOTTED_DATE
from messy_xlsx.normalization.whitespace import _OTHER_WS

# ============================================================================
# Config - Compiled patterns at module level for performance
# ============================================================================

CURRENCY_SYMBOLS = ["$", "€", "£", "¥", "₹", "CHF", "kr", "zł"]

# Pre-compile patterns
_currency_pattern = "|".join(re.escape(s) for s in CURRENCY_SYMBOLS)
_CURRENCY_RE = re.compile(_currency_pattern)
_amount = rf"(?:{_currency_pattern})?[\d,.\s]+(?:{_currency_pattern})?"
NUMBER_PATTERN = re.compile(rf"^(?:[+-]?{_amount}|\({_amount}\))$")

# Unambiguous decimal patterns (keep single-sep [1-9]\d{0,2}[.,]\d{3} ambiguous).
COMMA_DECIMAL_PATTERN = re.compile(
    r"^[+-]?(?:[1-9]\d{0,2}(?:\.\d{3})+,\d+|0,\d+|[1-9]\d{3,},\d+|[1-9]\d{0,2},(?:\d{1,2}|\d{4,}))$"
)
DOT_DECIMAL_PATTERN = re.compile(
    r"^[+-]?(?:[1-9]\d{0,2}(?:,\d{3})+\.\d+|0\.\d+|[1-9]\d{3,}\.\d+|[1-9]\d{0,2}\.(?:\d{1,2}|\d{4,}))$"
)
# Unambiguous thousands patterns (multi-group or paired with opposite decimal).
DOT_THOUSANDS_PATTERN = re.compile(r"^[+-]?[1-9]\d{0,2}(?:\.\d{3})+(?:,\d+|\.\d{3})$")
COMMA_THOUSANDS_PATTERN = re.compile(r"^[+-]?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+|,\d{3})$")
NUMERIC_CHARS_PATTERN = re.compile(r"^[+-]?[\d.,]+$")
_PADDED_INTEGER = f"[ {_OTHER_WS}]*0[0-9]+[ {_OTHER_WS}]*"

_VALID_DOT_MULTI_GROUP = re.compile(r"^[+-]?[1-9]\d{0,2}(?:\.\d{3}){2,}(?:,\d+)?$")
_VALID_COMMA_MULTI_GROUP = re.compile(r"^[+-]?[1-9]\d{0,2}(?:,\d{3}){2,}(?:\.\d+)?$")
_LEADING_ZERO_DOT_THOUSANDS = re.compile(r"^[+-]?0+\.")
_LEADING_ZERO_COMMA_THOUSANDS = re.compile(r"^[+-]?0+,")
_OVERLONG_DOT_GROUP = re.compile(r"^[+-]?\d+\.\d{4,}(?:,\d+)?$")
_OVERLONG_COMMA_GROUP = re.compile(r"^[+-]?\d+,\d{4,}(?:\.\d+)?$")


def _clean_locale_token(val: str) -> str | None:
    """Strip outer accounting parentheses, currency symbols, and spaces for locale voting."""
    s = val.strip()
    if not s:
        return None
    if len(s) >= 2 and s[0] == "(" and s[-1] == ")":
        s = s[1:-1].strip()
    s = _CURRENCY_RE.sub("", s).replace(" ", "").strip()
    if not s or not NUMERIC_CHARS_PATTERN.match(s):
        return None
    return s


def _has_invalid_thousands_grouping(text: pd.Series, thousands: str) -> bool:
    """Reject IPs, semver, dotted dates, leading-zero fractions, and 4+ digit tails."""
    if thousands == ".":
        multi = text.str.count(r"\.") >= 2
        if multi.any() and not text[multi].str.fullmatch(_VALID_DOT_MULTI_GROUP, na=True).all():
            return True
        if text.str.contains(_LEADING_ZERO_DOT_THOUSANDS, na=False).any():
            return True
        if text.str.fullmatch(_OVERLONG_DOT_GROUP, na=False).any():
            return True
    elif thousands == ",":
        multi = text.str.count(",") >= 2
        if multi.any() and not text[multi].str.fullmatch(_VALID_COMMA_MULTI_GROUP, na=True).all():
            return True
        if text.str.contains(_LEADING_ZERO_COMMA_THOUSANDS, na=False).any():
            return True
        if text.str.fullmatch(_OVERLONG_COMMA_GROUP, na=False).any():
            return True
    return False


# ============================================================================
# Core
# ============================================================================


class NumberNormalizer:
    """Normalize numbers with locale-aware parsing."""

    def __init__(
        self,
        decimal_separator: str | None = None,
        thousands_separator: str | None = None,
        *,
        infer_column_locale: bool = False,
    ):
        """Initialize normalizer."""
        self.decimal_separator = decimal_separator
        self.thousands_separator = thousands_separator
        self._infer_column_locale = infer_column_locale or (
            decimal_separator is None and thousands_separator is None
        )

    def normalize(
        self,
        df: pd.DataFrame,
        semantic_hints: dict[str, str] | None = None,
    ) -> pd.DataFrame:
        """Normalize numbers in DataFrame."""
        return self._normalize_frame(df, semantic_hints or {}, None)

    def _normalize_frame(
        self,
        df: pd.DataFrame,
        semantic_hints: dict[str, str],
        weights: np.ndarray | None,
    ) -> pd.DataFrame:
        df = df.copy(deep=False)

        locale = self._resolve_locale(df, weights)

        for idx in self._string_positions(df):
            col = df.columns[idx]
            series = df.iloc[:, idx]
            if col in semantic_hints:
                hint = semantic_hints[col].upper()
                if any(t in hint for t in ["VARCHAR", "TEXT", "STRING", "CHAR"]):
                    continue

            if self._looks_like_numbers(series):
                preserve_padding = col not in semantic_hints and identifier_column(str(col))
                converted = self._normalize_column(series, locale, preserve_padding)
                if converted is series:
                    continue
                # Nullable or mixed integer data can be promoted to float64,
                # even when every text token was parsed successfully.
                if pd.api.types.is_float_dtype(converted) and (converted.abs() >= 2**53).any():
                    continue
                df.isetitem(idx, converted)

        return df

    def _resolve_locale(
        self, df: pd.DataFrame, weights: np.ndarray | None = None
    ) -> tuple[str, str | None]:
        """Respect an explicit grouping separator even when inferring the decimal."""
        if self.decimal_separator is not None:
            return self.decimal_separator, self.thousands_separator
        decimal, thousands = self._detect_locale(df, weights)
        if self.thousands_separator is not None:
            thousands = self.thousands_separator
            if decimal == thousands:
                decimal = "," if thousands == "." else "."
        return decimal, thousands

    def _detect_locale(
        self, df: pd.DataFrame, weights: np.ndarray | None = None
    ) -> tuple[str, str]:
        """Detect number locale from DataFrame string tokens."""
        comma_decimal = dot_decimal = comma_thousands = dot_thousands = 0

        for idx in self._string_positions(df):
            weight = int(weights[idx]) if weights is not None else 1
            series = df.iloc[:, idx]
            if series.dtype == object:
                sample = [v for v in series.dropna().iloc[:50] if isinstance(v, str)]
            else:
                sample = non_null_text(series, 50)
            for raw in sample:
                val = _clean_locale_token(raw)
                if val is None:
                    continue
                comma_decimal += weight * bool(COMMA_DECIMAL_PATTERN.match(val))
                dot_decimal += weight * bool(DOT_DECIMAL_PATTERN.match(val))
                dot_thousands += weight * bool(DOT_THOUSANDS_PATTERN.match(val))
                comma_thousands += weight * bool(COMMA_THOUSANDS_PATTERN.match(val))

        if comma_decimal > dot_decimal and dot_thousands >= comma_thousands:
            return ",", "."
        if dot_decimal > comma_decimal and comma_thousands >= dot_thousands:
            return ".", ","
        if comma_decimal > dot_decimal and comma_thousands == 0:
            return ",", "."
        if dot_thousands > comma_thousands and dot_decimal == 0:
            return ",", "."

        return ".", ","

    def _looks_like_numbers(self, series: pd.Series) -> bool:
        """Check if column looks numeric."""
        sample = non_null_text(series, 50)

        if len(sample) == 0:
            return False

        grouping = self.thousands_separator
        if grouping and grouping not in {".", ",", " "}:
            sample = [value.replace(grouping, "") for value in sample]
        matches = sum(1 for val in sample if NUMBER_PATTERN.match(val.strip()))
        return matches > len(sample) * 0.5

    def _normalize_column(
        self, series: pd.Series, locale: tuple[str, str | None], preserve_padding: bool = False
    ) -> pd.Series:
        """
        Normalize numbers in a column using vectorized operations.

        Converts in single pass - if any value fails, returns original series.
        """
        # Preserve values that are already numeric (int/float/Decimal) in object columns.
        if series.dtype == object:
            already_numeric = series.map(
                lambda x: (
                    isinstance(x, (int, float, Decimal, np.integer, np.floating))
                    and not isinstance(x, bool)
                )
            )
            if already_numeric.any():
                str_mask = ~already_numeric & series.notna()
                if str_mask.any():
                    str_part = self._normalize_string_series(
                        series[str_mask], locale, preserve_padding
                    )
                    if not pd.api.types.is_numeric_dtype(str_part):
                        return series
                    result = pd.to_numeric(series.where(already_numeric), errors="coerce")
                    result[str_mask] = str_part
                    return result
                return pd.to_numeric(series, errors="coerce")

        return transform_strings(
            series, lambda s: self._normalize_string_series(s, locale, preserve_padding)
        )

    def _normalize_string_series(
        self, series: pd.Series, locale: tuple[str, str | None], preserve_padding: bool = False
    ) -> pd.Series:
        """Normalize a series of string values to numeric."""
        text = series.astype(str)
        special = r"[^0-9+-]|^0[0-9]" if preserve_padding else r"[^0-9+-]"
        if text.str.contains(special, na=False).any():
            if preserve_padding and text.str.fullmatch(_PADDED_INTEGER, na=False).any():
                return series
            if text.str.contains(r"[^0-9+.,-]", na=False).any():
                text = text.str.replace(_currency_pattern, "", regex=True).str.strip()
                text = text.str.replace(" ", "", regex=False)
                text = text.str.replace(r"^\(([^)]+)\)$", r"-\1", regex=True)
            normalized = self._normalize_separators(text, locale)
            if normalized is None:
                return series
            text = normalized
        elif (
            len(text) >= 512
            and isinstance(text.dtype, pd.StringDtype)
            and text.dtype.storage == "pyarrow"
            and not text.hasnans
        ):
            try:
                integers = pa.array(text).cast(pa.int64())
            except pa.ArrowInvalid:
                pass
            else:
                return pd.Series(integers, index=series.index, name=series.name, copy=True)

        result = pd.to_numeric(text, errors="coerce")
        if (result.isna() & series.notna()).any():
            return series

        return result

    def _normalize_mixed_separators(
        self, text: pd.Series, comma: pd.Series, dot: pd.Series, default_decimal: str
    ) -> pd.Series | None:
        """Normalize a column mixing explicit US and EU decimal tokens safely."""
        if text.str.fullmatch(DOTTED_DATE.pattern, na=False).any():
            return None
        use_comma = ~dot if default_decimal == "," else comma
        eu_tokens = text[use_comma]
        us_tokens = text[~use_comma]
        if _has_invalid_thousands_grouping(eu_tokens, ".") or _has_invalid_thousands_grouping(
            us_tokens, ","
        ):
            return None
        eu = text.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
        return text.str.replace(",", "", regex=False).where(~use_comma, eu)

    def _normalize_separators(
        self, text: pd.Series, locale: tuple[str, str | None]
    ) -> pd.Series | None:
        decimal, thousands = locale
        if self._infer_column_locale:
            comma = text.str.fullmatch(COMMA_DECIMAL_PATTERN.pattern, na=False)
            dot = text.str.fullmatch(DOT_DECIMAL_PATTERN.pattern, na=False)
            has_comma, has_dot = bool(comma.any()), bool(dot.any())
            if has_comma and has_dot:
                return self._normalize_mixed_separators(text, comma, dot, decimal)
            if has_comma:
                decimal, thousands = ",", "."
            elif has_dot:
                decimal, thousands = ".", ","
        if thousands == "." and text.str.fullmatch(DOTTED_DATE.pattern, na=False).any():
            return None
        if thousands and _has_invalid_thousands_grouping(text, thousands):
            return None
        if thousands:
            text = text.str.replace(thousands, "", regex=False)
        if decimal and decimal != ".":
            text = text.str.replace(decimal, ".", regex=False)
        return text

    def _string_positions(self, df: pd.DataFrame) -> list[int]:
        """Return positional indices for string-like columns."""
        return [
            idx
            for idx, dtype in enumerate(df.dtypes)
            if safe_is_object_dtype(dtype) or is_text_like_dtype(dtype)
        ]
