"""Missing value handling for DataFrame columns."""

# ============================================================================
# Imports
# ============================================================================

import numpy as np
import pandas as pd
import pyarrow as pa

from messy_xlsx.normalization._sample import (
    coerce_string_view,
    is_text_like_dtype,
    safe_is_object_dtype,
)
from messy_xlsx.normalization.whitespace import _ALL_WS_PATTERN

# ============================================================================
# Config
# ============================================================================

# Conservative list - clearly "missing" indicators
DEFAULT_MISSING_VALUES = [
    "NA",
    "N/A",
    "n/a",
    "#N/A",
    "null",
    "NULL",
    "None",
    "NONE",
    "nan",
    "NaN",
    "NAN",
    "<NA>",
    "#NA",
    "missing",
    "MISSING",
    "nil",
    "NIL",
]

# Aggressive list - includes ambiguous values (opt-in)
EXTENDED_MISSING_VALUES = [
    "-",
    "--",
    "---",
    ".",
    "..",
    "...",
    "?",
    "??",
    "???",
]


# ============================================================================
# Core
# ============================================================================


class MissingValueHandler:
    """
    Standardize missing value representations.

    By default, uses type-preserving replacement:
    - String columns: missing values -> None (not np.nan)
    - Numeric columns: missing values -> np.nan

    This prevents mixed-type columns that break downstream tools
    like PyArrow, BigQuery, and Parquet.
    """

    def __init__(
        self,
        extra_values: list[str] | None = None,
        empty_string_as_na: bool = True,
        use_extended_list: bool = False,
        preserve_types: bool = True,
    ):
        """
        Initialize handler.

        Args:
            extra_values: Additional strings to treat as missing
            empty_string_as_na: Treat empty strings as missing
            use_extended_list: Include ambiguous values like "-", ".", "?"
            preserve_types: Use type-appropriate null values (recommended)
        """
        self.missing_values = DEFAULT_MISSING_VALUES.copy()

        if use_extended_list:
            self.missing_values.extend(EXTENDED_MISSING_VALUES)

        if extra_values:
            self.missing_values.extend(extra_values)

        self.empty_string_as_na = empty_string_as_na
        self.preserve_types = preserve_types

    def normalize(
        self,
        df: pd.DataFrame,
        drop_empty_rows: bool = True,
        drop_empty_cols: bool = True,
    ) -> pd.DataFrame:
        """
        Handle missing values in DataFrame.

        Args:
            df: Input DataFrame
            drop_empty_rows: Remove rows that are entirely empty
            drop_empty_cols: Remove columns that are entirely empty

        Returns:
            DataFrame with standardized missing values
        """
        df = df.copy(deep=False)

        # Normalize Arrow string_view columns upfront so pandas replace/dropna/mask never crash.
        for idx in range(df.shape[1]):
            series = df.iloc[:, idx]
            coerced = coerce_string_view(series)
            if coerced is not series:
                df.isetitem(idx, coerced)

        if self.preserve_types:
            df = self._type_aware_replace(df)
        else:
            # Legacy behavior - replace all with np.nan
            df = df.replace(self.missing_values, np.nan)
            if self.empty_string_as_na:
                df = df.replace("", np.nan)
                df = df.replace(r"^\s*$", np.nan, regex=True)

        if drop_empty_rows:
            df = df.dropna(how="all")

        if drop_empty_cols:
            df = df.dropna(axis=1, how="all")

        return df.reset_index(drop=True)

    def _type_aware_replace(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Replace missing values using type-appropriate null values.

        - String/object columns: use None (preserves object dtype)
        - Numeric columns: use np.nan (standard for floats)
        - Other types: use pd.NA (pandas nullable)
        """
        missing_set = set(self.missing_values)
        if self.empty_string_as_na:
            missing_set.add("")

        for idx, dtype in enumerate(df.dtypes):
            is_arrow_dict_str = (
                isinstance(dtype, pd.ArrowDtype)
                and pa.types.is_dictionary(dtype.pyarrow_dtype)
                and (
                    pa.types.is_string(dtype.pyarrow_dtype.value_type)
                    or pa.types.is_large_string(dtype.pyarrow_dtype.value_type)
                )
            )
            if is_arrow_dict_str:
                series = df.iloc[:, idx].astype(pd.ArrowDtype(pa.string()))
                dtype = series.dtype
            elif (
                is_text_like_dtype(dtype)
                or safe_is_object_dtype(dtype)
                or isinstance(dtype, pd.CategoricalDtype)
            ):
                series = df.iloc[:, idx]
                if not is_text_like_dtype(dtype):
                    values = dtype.categories if isinstance(dtype, pd.CategoricalDtype) else series
                    if pd.api.types.infer_dtype(values, skipna=True) not in (
                        "mixed",
                        "mixed-integer",
                        "string",
                    ):
                        continue
            else:
                continue
            mask = series.isin(missing_set).fillna(False)
            if self.empty_string_as_na:
                mask |= series.str.fullmatch(_ALL_WS_PATTERN, na=False).fillna(False)
            if mask.any():
                bool_mask = mask.to_numpy(dtype=bool, na_value=False)
                if safe_is_object_dtype(dtype):
                    series.loc[bool_mask] = None
                else:
                    series = series.mask(bool_mask, pd.NA)
                df.isetitem(idx, series)

        return df
