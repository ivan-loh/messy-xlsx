"""Sampling and low-cardinality transforms for normalization."""

from collections.abc import Callable
from itertools import islice
from typing import Any

import pandas as pd
import pyarrow as pa


def is_arrow_string_dtype(dtype: Any) -> bool:
    """Return True for PyArrow string, large_string, or string_view extension dtypes."""
    if not isinstance(dtype, pd.ArrowDtype):
        return False
    pa_type = dtype.pyarrow_dtype
    return bool(
        pa.types.is_string(pa_type)
        or pa.types.is_large_string(pa_type)
        or pa.types.is_string_view(pa_type)
    )


def coerce_string_view(series: pd.Series) -> pd.Series:
    """Cast Arrow string_view to standard Arrow string via PyArrow so pandas .str works."""
    if isinstance(series.dtype, pd.ArrowDtype) and pa.types.is_string_view(
        series.dtype.pyarrow_dtype
    ):
        casted = series.array._pa_array.cast(pa.string())
        return pd.Series(
            casted, index=series.index, name=series.name, dtype=pd.ArrowDtype(pa.string())
        )
    return series


def is_text_like_dtype(dtype: Any) -> bool:
    """Return True for pandas StringDtype or PyArrow string extension dtypes."""
    return isinstance(dtype, pd.StringDtype) or is_arrow_string_dtype(dtype)


def safe_is_object_dtype(dtype: Any) -> bool:
    """Check object dtype without triggering NotImplementedError on Arrow string_view."""
    return not isinstance(dtype, pd.ArrowDtype) and pd.api.types.is_object_dtype(dtype)


def non_null_sample(series: pd.Series, size: int) -> pd.Series:
    """Return the first non-null values without filtering the entire column."""
    # For short sparse columns a second slice, dropna and concat are more
    # expensive than inspecting a single bounded chunk.
    if len(series) <= 512:
        return series.dropna().iloc[:size]
    sample = series.iloc[: size * 2].dropna().iloc[:size]
    if len(sample) == size or len(series) <= size * 2:
        return sample

    # Sparse reports can start with many empty rows. Bound the temporary
    # allocation while retaining exactly the same first non-null values.
    parts = [sample]
    needed = size - len(sample)
    for offset in range(size * 2, len(series), 4096):
        chunk = series.iloc[offset : offset + 4096].dropna().iloc[:needed]
        if len(chunk):
            parts.append(chunk)
            needed -= len(chunk)
            if not needed:
                break
    return pd.concat(parts)


def non_null_text(series: pd.Series, size: int) -> list[str]:
    """Avoid pandas slicing and re-casting short, already-string columns."""
    series = coerce_string_view(series)
    if isinstance(series.dtype, pd.StringDtype) and len(series) <= 512:
        values = series.to_numpy(dtype=object, na_value=None)
        return list(islice((v for v in values if v is not None), size))
    return list(non_null_sample(series, size).astype(str))


def transform_strings(series: pd.Series, transform: Callable[[pd.Series], pd.Series]) -> pd.Series:
    """Transform repeated labels once and expand them in the original order."""
    if not isinstance(series.dtype, pd.StringDtype) or len(series) < 2048:
        return transform(series)

    # Sample across the whole column to avoid allocating a dictionary of
    # unique IDs for high-cardinality data. The sample only chooses the path.
    if series.iloc[:: len(series) // 128].nunique() > 32:
        return transform(series)

    codes, values = series.factorize(use_na_sentinel=False)
    unique = pd.Series(values)
    result = transform(unique)
    if result is unique:
        return series
    return pd.Series(result.array.take(codes), index=series.index, name=series.name)
