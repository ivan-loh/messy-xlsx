"""Sampling and low-cardinality transforms for normalization."""

from collections.abc import Callable
from itertools import islice

import pandas as pd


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
