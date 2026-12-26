"""Type coercion for BigQuery/Arrow compatibility."""

# ============================================================================
# Imports
# ============================================================================

from datetime import date, datetime
from decimal import Decimal
from typing import Any

import numpy as np
import pandas as pd
import pyarrow as pa

from messy_xlsx.normalization._sample import coerce_string_view, safe_is_object_dtype

_MIN_INT64 = -(2**63)
_MAX_INT64 = 2**63 - 1
_MIXED_KINDS = frozenset({"mixed", "mixed-integer", "mixed-integer-float", "complex"})
_MAX_ARROW_DECIMAL_PRECISION = 76


def _stringify_series(series: pd.Series) -> pd.Series:
    """Convert non-null values to strings while keeping all null markers (including NaT) as None."""
    return series.map(str, na_action="ignore").where(series.notna(), None)


def _needs_decimal_stringify(values: list[Any]) -> bool:
    """Return True if Decimals are non-finite or exceed Arrow decimal256 (76-digit) precision."""
    max_int = 0
    max_frac = 0
    for val in values:
        if not isinstance(val, Decimal):
            continue
        if not val.is_finite():
            return True
        tup = val.as_tuple()
        exp = tup.exponent
        if not isinstance(exp, int):
            return True
        n_digits = len(tup.digits)
        if exp >= 0:
            int_digits = n_digits + exp
            frac_digits = 0
        else:
            frac_digits = -exp
            int_digits = max(0, n_digits + exp)
        max_int = max(max_int, int_digits)
        max_frac = max(max_frac, frac_digits)
    return (max_int + max_frac) > _MAX_ARROW_DECIMAL_PRECISION


def _needs_object_stringify(series: pd.Series, kind: str) -> bool:
    """Detect object columns that crash PyArrow or suffer silent Arrow conversion loss."""
    if kind in _MIXED_KINDS:
        return True
    if kind not in ("date", "datetime", "integer", "decimal"):
        return False
    values = series.dropna().tolist()
    if not values:
        return False
    if kind == "date":
        has_dt = any(isinstance(v, datetime) for v in values)
        has_plain_date = any(type(v) is date for v in values)
        return has_dt and has_plain_date
    if kind == "datetime":
        has_tz = any(isinstance(v, datetime) and v.tzinfo is not None for v in values)
        has_naive = any(isinstance(v, datetime) and v.tzinfo is None for v in values)
        return has_tz and has_naive
    if kind == "integer":
        return any(
            isinstance(v, (int, np.integer))
            and not isinstance(v, bool)
            and (int(v) > _MAX_INT64 or int(v) < _MIN_INT64)
            for v in values
        )
    return _needs_decimal_stringify(values)


# ============================================================================
# Core
# ============================================================================


class TypeCoercionNormalizer:
    """
    Ensure columns have consistent types for BigQuery/Arrow compatibility.

    Mixed-type object columns and PyArrow/BigQuery-incompatible values
    (mixed date/datetime, mixed tz/naive, >int64 integers, extreme Decimals,
    complex numbers, nested Arrow arrays, mixed Categoricals, Sparse arrays)
    are coerced to clean flat Arrow-compatible types.
    """

    def normalize(self, df: pd.DataFrame) -> pd.DataFrame:
        """Coerce PyArrow/BigQuery-incompatible columns to consistent flat types."""
        df = df.copy(deep=False)

        for idx, dtype in enumerate(df.dtypes):
            series = df.iloc[:, idx]
            converted = self._coerce_column(series, dtype)
            if converted is not series:
                df.isetitem(idx, converted)

        return df

    def _coerce_column(self, series: pd.Series, dtype: Any) -> pd.Series:
        """Dispatch per-dtype Arrow/BigQuery compatibility checks."""
        if isinstance(dtype, pd.ArrowDtype):
            return self._coerce_arrow_column(series, dtype)
        if isinstance(dtype, pd.SparseDtype):
            dense = series.sparse.to_dense()
            return self._coerce_column(dense, dense.dtype)
        if isinstance(dtype, pd.CategoricalDtype):
            cats = pd.Series(dtype.categories)
            if self._coerce_column(cats, cats.dtype) is not cats:
                return _stringify_series(series.astype(object))
            return series
        if pd.api.types.is_complex_dtype(dtype):
            return _stringify_series(series)
        if (dtype == np.uint64 or str(dtype) == "UInt64") and (
            (series > np.uint64(_MAX_INT64)).fillna(False).any()
        ):
            return _stringify_series(series)
        if safe_is_object_dtype(dtype):
            return self._coerce_object_column(series)
        return series

    @staticmethod
    def _coerce_arrow_column(series: pd.Series, dtype: pd.ArrowDtype) -> pd.Series:
        pa_type = dtype.pyarrow_dtype
        if pa.types.is_string_view(pa_type):
            return coerce_string_view(series)
        if pa.types.is_nested(pa_type):
            return _stringify_series(series)
        if pa.types.is_uint64(pa_type) and (series > np.uint64(_MAX_INT64)).fillna(False).any():
            return _stringify_series(series)
        if pa.types.is_dictionary(pa_type) and pa.types.is_uint64(pa_type.value_type):
            vals = series.astype(pd.ArrowDtype(pa.uint64()))
            if (vals > np.uint64(_MAX_INT64)).fillna(False).any():
                return _stringify_series(vals)
        return series

    def _coerce_object_column(self, series: pd.Series) -> pd.Series:
        """Coerce incompatible object columns to Arrow-safe strings."""
        kind = pd.api.types.infer_dtype(series, skipna=True)
        if not _needs_object_stringify(series, kind):
            return series
        return _stringify_series(series)
