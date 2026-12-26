"""Whitespace normalization for DataFrame columns."""

# ============================================================================
# Imports
# ============================================================================

import re

import pandas as pd

from messy_xlsx.normalization._sample import (
    coerce_string_view,
    is_text_like_dtype,
    safe_is_object_dtype,
    transform_strings,
)

# ============================================================================
# Patterns
# ============================================================================

# A pattern string keeps replacement on Arrow's native path. Its \s is ASCII
# only, so spell out Python's Unicode whitespace characters for both backends.
_OTHER_WS = "\t-\r\x1c-\x1f\x85\xa0\u1680\u2000-\u200a\u2028\u2029\u202f\u205f\u3000"
_ALL_WS_PATTERN = f"[ {_OTHER_WS}]+"
_MAY_NEED_CLEANING = f"^ | $|  |[{_OTHER_WS}]"
_HORIZONTAL_WS_PATTERN = "[ \t\xa0]+"


# ============================================================================
# Core
# ============================================================================


class WhitespaceNormalizer:
    """Clean whitespace issues in text data."""

    def normalize(
        self,
        df: pd.DataFrame,
        preserve_linebreaks: bool = False,
    ) -> pd.DataFrame:
        """Normalize whitespace in all string columns."""
        df = df.copy(deep=False)

        for idx, dtype in enumerate(df.dtypes):
            if safe_is_object_dtype(dtype) or is_text_like_dtype(dtype):
                series = df.iloc[:, idx]
                cleaned = self._normalize_column(series, preserve_linebreaks)
                if cleaned is not series:
                    df.isetitem(idx, cleaned)

        return df

    def _normalize_column(
        self,
        series: pd.Series,
        preserve_linebreaks: bool,
    ) -> pd.Series:
        """Normalize whitespace in a single column."""
        series = coerce_string_view(series)
        pattern = _HORIZONTAL_WS_PATTERN if preserve_linebreaks else _ALL_WS_PATTERN
        if series.dtype == object:
            kind = pd.api.types.infer_dtype(series, skipna=True)
            if kind in ("mixed", "mixed-integer"):
                # Sampling the first rows can silently stringify later numbers.
                regex = re.compile(pattern)
                return pd.Series(
                    [regex.sub(" ", v).strip() if isinstance(v, str) else v for v in series],
                    index=series.index,
                    dtype=object,
                )
            if kind != "string":
                return series

        # Both replace and strip can allocate full-size string buffers. A
        # boolean scan lets long, already-clean labels keep their input data.
        if (
            isinstance(series.dtype, pd.StringDtype)
            and len(series) >= 2048
            and not series.str.contains(_MAY_NEED_CLEANING, na=False).any()
        ):
            return series

        return transform_strings(
            series, lambda s: s.str.replace(pattern, " ", regex=True).str.strip()
        )
