"""Semantic type inference from column names."""

# ============================================================================
# Imports
# ============================================================================

import re
from typing import Any

import pandas as pd
import pyarrow as pa

from messy_xlsx.normalization._columns import identifier_column
from messy_xlsx.normalization._sample import is_text_like_dtype
from messy_xlsx.normalization.dates import is_date_column_name


def _is_numeric_dtype(dtype: Any) -> bool:
    """Detect numeric dtypes (including nullable Int64/Float64 and PyArrow numbers/decimals)."""
    if is_text_like_dtype(dtype):
        return False
    if isinstance(dtype, pd.ArrowDtype):
        pa_type = dtype.pyarrow_dtype
        return bool(
            pa.types.is_integer(pa_type)
            or pa.types.is_floating(pa_type)
            or pa.types.is_decimal(pa_type)
        )
    return bool(pd.api.types.is_numeric_dtype(dtype) and not pd.api.types.is_bool_dtype(dtype))


def _is_temporal_dtype(dtype: Any) -> bool:
    """Detect datetime/date dtypes (including PyArrow date32/date64/timestamp)."""
    if isinstance(dtype, pd.ArrowDtype):
        pa_type = dtype.pyarrow_dtype
        return bool(pa.types.is_timestamp(pa_type) or pa.types.is_date(pa_type))
    return bool(pd.api.types.is_datetime64_any_dtype(dtype))


# ============================================================================
# Config
# ============================================================================

NUMERIC_PATTERNS = [
    r".*amount.*",
    r".*price.*",
    r".*cost.*",
    r".*revenue.*",
    r".*total.*",
    r".*sum.*",
    r".*value.*",
    r".*balance.*",
    r".*qty.*",
    r".*quantity.*",
    r".*count.*",
    r".*sales.*",
    r".*profit.*",
    r".*expense.*",
    r".*fee.*",
    r".*charge.*",
    r".*rate.*",
    r".*percent.*",
    r".*margin.*",
    r".*weight.*",
    r".*height.*",
    r".*width.*",
    r".*length.*",
    r".*size.*",
    r".*tax.*",
    r".*discount.*",
]

TEXT_ID_PATTERNS = [
    r"^(?:batch|tracking)$",
    r".*phone.*",
    r".*fax.*",
    r".*ssn.*",
    r".*ein.*",
    r".*iban.*",
    r".*swift.*",
]

DATE_PATTERNS = [
    r".*date.*",
    r".*time.*",
    r".*timestamp.*",
    r".*when.*",
    r".*created.*",
    r".*modified.*",
    r".*updated.*",
    r".*due.*",
    r".*start.*",
    r"(?:.*[^a-z])?end(?:$|[^a-z])",
    r".*period.*",
    r".*born.*",
    r".*birth.*",
    r".*expir.*",
    r".*valid.*",
]

# Standalone temporal component names should be treated as numeric, not dates.
# "year", "month", "day" by themselves are typically numeric columns (e.g., year=2024).
# Only compound names like "birth_date" or "start_day" should be treated as dates.
_STANDALONE_TEMPORAL_COMPONENTS = re.compile(r"^(year|month|day|fiscal.?year)$", re.IGNORECASE)


# ============================================================================
# Core
# ============================================================================


class SemanticTypeInference:
    """Infer column types from semantic patterns in names."""

    def infer_types(self, df: pd.DataFrame) -> dict[str, str]:
        """Infer types for all columns based on names."""
        hints = {}

        for col in df.columns:
            inferred = self._infer_from_name(str(col))
            if inferred:
                hints[col] = inferred

        return hints

    def _infer_from_name(self, col_name: str) -> str | None:
        """Infer type from column name."""
        col_lower = col_name.lower().strip()

        # Standalone temporal component names (year, month, day) are numeric, not dates
        if _STANDALONE_TEMPORAL_COMPONENTS.match(col_lower):
            return "DECIMAL"

        if is_date_column_name(col_name):
            return "TIMESTAMP"

        if identifier_column(col_name):
            return "VARCHAR"

        for pattern in TEXT_ID_PATTERNS:
            if re.match(pattern, col_lower):
                return "VARCHAR"

        for pattern in NUMERIC_PATTERNS:
            if re.match(pattern, col_lower):
                return "DECIMAL"

        return None

    def detect_type_contamination(
        self,
        df: pd.DataFrame,
        hints: dict[str, str] | None = None,
    ) -> list[dict]:
        """Detect when inferred type doesn't match actual data type."""
        warnings = []
        hints = hints or self.infer_types(df)
        first_dtype: dict[Any, Any] = {}
        for name, dtype in df.dtypes.items():
            first_dtype.setdefault(name, dtype)

        for col, expected_type in hints.items():
            if col not in first_dtype:
                continue

            dtype_obj = first_dtype[col]
            actual_dtype = str(dtype_obj)

            if expected_type == "DECIMAL":
                if _is_temporal_dtype(dtype_obj):
                    warnings.append(
                        {
                            "column": col,
                            "expected": "numeric",
                            "actual": actual_dtype,
                            "suggestion": f'type_hints: {{"{col}": "DECIMAL"}}',
                        }
                    )

            elif expected_type == "VARCHAR":
                if _is_numeric_dtype(dtype_obj):
                    warnings.append(
                        {
                            "column": col,
                            "expected": "text",
                            "actual": actual_dtype,
                            "suggestion": f'type_hints: {{"{col}": "VARCHAR"}}',
                        }
                    )

            elif expected_type == "TIMESTAMP" and _is_numeric_dtype(dtype_obj):
                warnings.append(
                    {
                        "column": col,
                        "expected": "datetime",
                        "actual": actual_dtype,
                        "suggestion": f'type_hints: {{"{col}": "TIMESTAMP"}}',
                    }
                )

        return warnings
