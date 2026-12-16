"""Locale-aware number normalization."""

# ============================================================================
# Imports
# ============================================================================

import re

import numpy as np
import pandas as pd
import pyarrow as pa

from messy_xlsx.normalization._columns import identifier_column
from messy_xlsx.normalization._sample import non_null_text, transform_strings
from messy_xlsx.normalization.dates import DOTTED_DATE
from messy_xlsx.normalization.whitespace import _OTHER_WS

# ============================================================================
# Config - Compiled patterns at module level for performance
# ============================================================================

CURRENCY_SYMBOLS = ["$", "€", "£", "¥", "₹", "CHF", "kr", "zł"]

# Pre-compile patterns
_currency_pattern = "|".join(re.escape(s) for s in CURRENCY_SYMBOLS)
_amount = rf"(?:{_currency_pattern})?[\d,.\s]+"
NUMBER_PATTERN = re.compile(rf"^(?:[+-]?{_amount}|\({_amount}\))$")
COMMA_DECIMAL_PATTERN = re.compile(r"\d,\d{1,2}$")
DOT_DECIMAL_PATTERN = re.compile(r"\d\.\d{1,2}$")
DOT_THOUSANDS_PATTERN = re.compile(r"\d\.\d{3}")
COMMA_THOUSANDS_PATTERN = re.compile(r"\d,\d{3}")
NUMERIC_CHARS_PATTERN = re.compile(r"[\d.,\s]+")
_PADDED_INTEGER = f"[ {_OTHER_WS}]*0[0-9]+[ {_OTHER_WS}]*"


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
        """Detect number locale from DataFrame."""
        comma_decimal = dot_decimal = comma_thousands = dot_thousands = 0

        for idx in self._string_positions(df):
            # A run of repeated columns still contributes once per column.
            weight = int(weights[idx]) if weights is not None else 1
            sample = non_null_text(df.iloc[:, idx], 50)
            for val in sample:
                if NUMERIC_CHARS_PATTERN.match(val):
                    comma_decimal += weight * bool(COMMA_DECIMAL_PATTERN.search(val))
                    dot_decimal += weight * bool(DOT_DECIMAL_PATTERN.search(val))
                    dot_thousands += weight * bool(DOT_THOUSANDS_PATTERN.search(val))
                    comma_thousands += weight * bool(COMMA_THOUSANDS_PATTERN.search(val))

        # Strong evidence: both decimal and thousands patterns agree
        if comma_decimal > dot_decimal and dot_thousands >= comma_thousands:
            return ",", "."
        if dot_decimal > comma_decimal and comma_thousands >= dot_thousands:
            return ".", ","

        # Weaker evidence: only decimal pattern, no contradicting thousands pattern
        if comma_decimal > dot_decimal and comma_thousands == 0:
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
        # Preserve values that are already numeric (int/float) in object dtype columns.
        # Stringifying them and re-parsing through locale rules corrupts values
        # (e.g., 850000.0 → "850000.0" → strip "." as thousands sep → 8500000).
        if series.dtype == object:
            already_numeric = series.map(
                lambda x: (
                    isinstance(x, (int, float, np.integer, np.floating)) and not isinstance(x, bool)
                )
            )
            if already_numeric.any():
                str_mask = ~already_numeric & series.notna()
                if str_mask.any():
                    str_part = self._normalize_string_series(
                        series[str_mask], locale, preserve_padding
                    )
                    # If string values couldn't be converted to numeric,
                    # the column is truly mixed — return original unchanged
                    if not pd.api.types.is_numeric_dtype(str_part):
                        return series
                    result = pd.to_numeric(series.where(already_numeric), errors="coerce")
                    result[str_mask] = str_part
                    return result
                # All non-null values are already numeric
                return pd.to_numeric(series, errors="coerce")

        return transform_strings(
            series, lambda s: self._normalize_string_series(s, locale, preserve_padding)
        )

    def _normalize_string_series(
        self, series: pd.Series, locale: tuple[str, str | None], preserve_padding: bool = False
    ) -> pd.Series:
        """Normalize a series of string values to numeric."""
        text = series.astype(str)
        # Include possible padding in the existing scan for non-integer
        # tokens. Check beyond the sample without rescanning ordinary IDs.
        special = r"[^0-9+-]|^0[0-9]" if preserve_padding else r"[^0-9+-]"
        if text.str.contains(special, na=False).any():
            if preserve_padding and text.str.fullmatch(_PADDED_INTEGER, na=False).any():
                return series
            # A decimal or grouping mark alone needs no currency, whitespace
            # or accounting rewrites. Avoid allocating those string buffers.
            if text.str.contains(r"[^0-9+.,-]", na=False).any():
                text = text.str.replace(_currency_pattern, "", regex=True).str.strip()
                text = text.str.replace(" ", "", regex=False)
                text = text.str.replace(r"^\(([^)]+)\)$", r"-\1", regex=True)
            text = self._normalize_separators(text, locale)
        elif (
            len(text) >= 512
            and isinstance(text.dtype, pd.StringDtype)
            and text.dtype.storage == "pyarrow"
            and not text.hasnans
        ):
            # Plain integer text can stay in Arrow buffers. Keep pandas'
            # existing handling for nulls, overflow and unsupported signs.
            try:
                integers = pa.array(text).cast(pa.int64())
            except pa.ArrowInvalid:
                pass
            else:
                # Arrow's view is read-only. Callers must be able to edit the result.
                return pd.Series(integers, index=series.index, name=series.name, copy=True)

        result = pd.to_numeric(text, errors="coerce")
        if (result.isna() & series.notna()).any():
            return series

        return result

    def _normalize_separators(self, text: pd.Series, locale: tuple[str, str | None]) -> pd.Series:
        decimal, thousands = locale
        # Unambiguous decimal evidence in this column takes precedence over
        # the workbook sample, but never over explicit separator settings.
        if self._infer_column_locale:
            comma = text.str.contains(COMMA_DECIMAL_PATTERN.pattern, na=False)
            has_comma = comma.any()
            dot = text.str.contains(DOT_DECIMAL_PATTERN.pattern, na=False)
            has_dot = dot.any()
            if has_comma and has_dot:
                # Only override the fallback for tokens with clear decimal
                # evidence. Never strip the dots from a date to make an integer.
                if text.str.fullmatch(DOTTED_DATE.pattern, na=False).any():
                    return text
                use_comma = ~dot if decimal == "," else comma
                eu = text.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
                return text.str.replace(",", "", regex=False).where(~use_comma, eu)
            if has_comma:
                decimal, thousands = ",", "."
            elif has_dot:
                decimal, thousands = ".", ","
        # Check the column's final grouping separator. Stripping dots from
        # 31.01.2024 would make it look like a valid integer.
        if thousands == "." and text.str.fullmatch(DOTTED_DATE.pattern, na=False).any():
            return text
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
            if pd.api.types.is_object_dtype(dtype) or isinstance(dtype, pd.StringDtype)
        ]
