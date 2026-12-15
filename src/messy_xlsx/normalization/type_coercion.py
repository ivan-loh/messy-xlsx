"""Type coercion for BigQuery/Arrow compatibility."""

# ============================================================================
# Imports
# ============================================================================

import pandas as pd

# ============================================================================
# Core
# ============================================================================


class TypeCoercionNormalizer:
    """
    Ensure columns have consistent types for BigQuery/Arrow compatibility.

    Mixed-type object columns (containing both strings and numbers) are
    converted to strings to prevent Arrow conversion failures.
    """

    def normalize(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Coerce mixed-type columns to consistent types.

        - Object columns with mixed types → all strings
        - Preserves None/NaN as null values
        """
        df = df.copy(deep=False)

        for idx, dtype in enumerate(df.dtypes):
            if pd.api.types.is_object_dtype(dtype):
                series = df.iloc[:, idx]
                converted = self._coerce_object_column(series)
                if converted is not series:
                    df.isetitem(idx, converted)

        return df

    def _coerce_object_column(self, series: pd.Series) -> pd.Series:
        """
        Coerce object column to consistent type.

        If column has mixed types (e.g., strings and ints), convert all to string.
        """
        # A mixed value can appear anywhere. pandas scans the underlying
        # object array in native code, without materializing a non-null copy.
        kind = pd.api.types.infer_dtype(series, skipna=True)
        if kind not in ("mixed", "mixed-integer", "mixed-integer-float"):
            return series

        return series.map(str, na_action="ignore")
