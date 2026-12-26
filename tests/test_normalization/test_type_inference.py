"""Unit and contract tests for SemanticTypeInference and _sample helpers."""

from __future__ import annotations

import pandas as pd
import pytest

from messy_xlsx.normalization._sample import non_null_sample, non_null_text, transform_strings
from messy_xlsx.normalization.type_inference import SemanticTypeInference

pytestmark = pytest.mark.contract


def test_semantic_type_inference_covers_all_pattern_families():
    """Verify standalone temporal, date, identifier, TEXT_ID, numeric, and unknown column inference."""
    infer = SemanticTypeInference()
    df = pd.DataFrame(
        {
            "year": [2024],
            "month": [1],
            "fiscal_year": [2024],
            "created_at": ["2024-01-01"],
            "order_id": ["001"],
            "phone_number": ["555-555-0100"],
            "iban": ["DE001234"],
            "batch": ["B01"],
            "tracking": ["TRK01"],
            "unit_price": [19.99],
            "notes": ["plain"],
        }
    )

    hints = infer.infer_types(df)
    assert hints == {
        "year": "DECIMAL",
        "month": "DECIMAL",
        "fiscal_year": "DECIMAL",
        "created_at": "TIMESTAMP",
        "order_id": "VARCHAR",
        "phone_number": "VARCHAR",
        "iban": "VARCHAR",
        "batch": "VARCHAR",
        "tracking": "VARCHAR",
        "unit_price": "DECIMAL",
    }


def test_detect_type_contamination_covers_decimal_varchar_timestamp_and_missing_cols():
    """All three contamination branches (DECIMAL+datetime, VARCHAR+numeric, TIMESTAMP+numeric) report actionable warnings."""
    infer = SemanticTypeInference()
    df = pd.DataFrame(
        {
            "unit_price": pd.to_datetime(["2024-01-01", "2024-01-02"]),
            "order_id": [101, 102],
            "created_at": [45292, 45293],
            "ok_amount": [10.5, 20.5],
        }
    )

    warnings = infer.detect_type_contamination(
        df,
        hints={
            "unit_price": "DECIMAL",
            "order_id": "VARCHAR",
            "created_at": "TIMESTAMP",
            "ok_amount": "DECIMAL",
            "nonexistent_col": "VARCHAR",
        },
    )
    by_col = {w["column"]: w for w in warnings}
    assert set(by_col) == {"unit_price", "order_id", "created_at"}
    assert by_col["unit_price"]["expected"] == "numeric"
    assert by_col["order_id"]["expected"] == "text"
    assert by_col["created_at"]["expected"] == "datetime"


def test_detect_type_contamination_handles_nullable_and_arrow_dtypes():
    """Int64, Float64, ArrowDtype(float64/decimal/date32/dictionary) are classified accurately."""
    from decimal import Decimal

    import pyarrow as pa

    infer = SemanticTypeInference()
    df = pd.DataFrame(
        {
            "order_id": pd.Series([1, 2], dtype="Int64"),
            "sku": pd.Series([1.5, 2.5], dtype=pd.ArrowDtype(pa.float64())),
            "code": pd.Series(
                [Decimal("1.5"), Decimal("2.5")], dtype=pd.ArrowDtype(pa.decimal128(10, 1))
            ),
            "unit_price": pd.Series(
                pa.array([19723, 19724], type=pa.date32()), dtype=pd.ArrowDtype(pa.date32())
            ),
            "note_dict": pd.Series(
                pa.array(["a", "b"]).dictionary_encode(),
                dtype=pd.ArrowDtype(pa.dictionary(pa.int32(), pa.string())),
            ),
        }
    )
    warnings = infer.detect_type_contamination(
        df,
        hints={
            "order_id": "VARCHAR",
            "sku": "VARCHAR",
            "code": "VARCHAR",
            "unit_price": "DECIMAL",
            "note_dict": "VARCHAR",
        },
    )
    by_col = {w["column"]: w for w in warnings}
    assert set(by_col) == {"order_id", "sku", "code", "unit_price"}


def test_non_null_sample_sparse_multi_chunk_and_exhaustion():
    """Exercise >512-row sparse sampling across empty chunks, partial fills, and full exhaustion."""
    # All-empty first 4096 chunk, partial non-nulls in second chunk, exhausted before reaching size=5
    sparse = pd.Series([None] * 4500 + ["a", None, "b"] + [None] * 500, dtype="string")
    assert non_null_sample(sparse, 5).tolist() == ["a", "b"]
    assert non_null_text(sparse, 5) == ["a", "b"]

    # Non-nulls across two chunks reaching exact size=3 and breaking early
    multi = pd.Series([None] * 200 + ["x"] + [None] * 4100 + ["y", "z", "w"], dtype="string")
    assert non_null_sample(multi, 3).tolist() == ["x", "y", "z"]

    # transform_strings identity fast-path when transform returns unique unchanged
    repeated = pd.Series(["alpha", "beta"] * 1200, dtype="string")
    assert transform_strings(repeated, lambda s: s) is repeated
