"""Contract tests for TypeCoercionNormalizer with real PyArrow validation."""

from __future__ import annotations

import numpy as np
import pandas as pd
import pyarrow as pa
import pytest

from messy_xlsx.normalization.type_coercion import TypeCoercionNormalizer

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    ("values", "expected"),
    [
        (["foo", 42, "bar"], ["foo", "42", "bar"]),
        (["foo", 3.14, "bar"], ["foo", "3.14", "bar"]),
        (["foo", True, 1], ["foo", "True", "1"]),
    ],
)
def test_mixed_object_columns_coerce_to_arrow_compatible_strings(values, expected):
    """Mixed-type object columns coerce to consistent strings that validate cleanly in PyArrow."""
    df = pd.DataFrame({"a": pd.array(values, dtype=object)})
    snapshot = list(df["a"])

    result = TypeCoercionNormalizer().normalize(df)

    assert list(df["a"]) == snapshot
    assert list(result["a"]) == expected
    table = pa.Table.from_pandas(result, preserve_index=False)
    table.validate(full=True)
    assert table.to_pydict() == {"a": expected}


@pytest.mark.parametrize("null_val", [None, np.nan, pd.NA])
def test_null_markers_survive_mixed_type_coercion_as_arrow_nulls(null_val):
    """None, np.nan, and pd.NA remain nulls (never 'nan'/'None'/'<NA>') after coercion."""
    df = pd.DataFrame({"a": pd.array(["foo", null_val, 42], dtype=object)})
    result = TypeCoercionNormalizer().normalize(df)

    assert result["a"].iloc[0] == "foo"
    assert pd.isna(result["a"].iloc[1])
    assert result["a"].iloc[2] == "42"
    table = pa.Table.from_pandas(result, preserve_index=False)
    table.validate(full=True)
    assert table.to_pydict() == {"a": ["foo", None, "42"]}


def test_homogeneous_and_non_object_columns_are_not_stringified():
    """Homogeneous object (str/int/float/all-null) and native typed columns stay untouched."""
    df = pd.DataFrame(
        {
            "pure_str": pd.array(["x", float("nan"), "y"], dtype=object),
            "pure_int": pd.array([np.int32(1), np.int64(2), 3], dtype=object),
            "pure_float": pd.array([np.float32(1.0), np.float64(2.5), 3.0], dtype=object),
            "all_null": pd.array([None, None, None], dtype=object),
            "native_int": [10, 20, 30],
            "mixed": pd.array(["a", 1, "b"], dtype=object),
        }
    )

    result = TypeCoercionNormalizer().normalize(df)

    assert all(isinstance(v, (int, np.integer)) for v in result["pure_int"])
    assert all(isinstance(v, (float, np.floating)) for v in result["pure_float"])
    assert list(result["native_int"]) == [10, 20, 30]
    assert list(result["mixed"]) == ["a", "1", "b"]
    pa.Table.from_pandas(result, preserve_index=False).validate(full=True)


def test_duplicate_column_labels_coerce_independently():
    """Duplicate column labels do not collide when only one duplicate has mixed types."""
    df = pd.DataFrame(
        [[1, "x"], [2, 99]],
        columns=["dup", "dup"],
        dtype=object,
    )
    result = TypeCoercionNormalizer().normalize(df)
    assert result.iloc[:, 0].tolist() == [1, 2]
    assert result.iloc[:, 1].tolist() == ["x", "99"]


def test_pyarrow_hard_edge_cases_dates_tz_huge_ints_decimals_complex_and_arrow_dtypes():
    """Mixed datetime/date, tz/naive, >int64, uint64>int64, extreme Decimals, complex, nested Arrow, and NaT all export cleanly."""
    from datetime import UTC, date, datetime
    from decimal import Decimal

    df = pd.DataFrame(
        {
            "dt_date": pd.array([datetime(2024, 1, 1, 12, 30), date(2024, 1, 2)], dtype=object),
            "date_dt": pd.array([date(2024, 1, 2), datetime(2024, 1, 1, 12, 30)], dtype=object),
            "tz_naive": pd.array(
                [datetime(2024, 1, 1, 10, 0, tzinfo=UTC), datetime(2024, 1, 1, 10, 0)],
                dtype=object,
            ),
            "huge_int": pd.array([2**63 + 7, 1], dtype=object),
            "neg_huge_int": pd.array([-(2**63) - 1, 0], dtype=object),
            "u64_big": pd.Series([2**63 + 5, 10], dtype="uint64"),
            "dec_inf": pd.array([Decimal("1.5"), Decimal("Infinity")], dtype=object),
            "dec_wide": pd.array([Decimal("1E+40"), Decimal("1E-40")], dtype=object),
            "cplx": pd.Series([1 + 2j, 3 + 4j]),
            "nested_arrow": pd.Series([[1, 2], [3]], dtype=pd.ArrowDtype(pa.list_(pa.int64()))),
            "mixed_cat": pd.Categorical(["a", 1]),
            "mixed_nat": pd.array(["alpha", pd.NaT], dtype=object),
            "str_view": pd.Series(["hello", "world"], dtype=pd.ArrowDtype(pa.string_view())),
        }
    )

    result = TypeCoercionNormalizer().normalize(df)
    table = pa.Table.from_pandas(result, preserve_index=False)
    table.validate(full=True)
    for field in table.schema:
        assert not pa.types.is_nested(field.type), field
        assert not pa.types.is_uint64(field.type), field
    # Mixed NaT becomes None (not NaT) so round-trip matches exactly
    assert result["mixed_nat"].iloc[1] is None
    # date + datetime does not silently truncate time component
    assert any("12:30" in str(v) for v in result["date_dt"])


def test_drop_conditions_and_drop_regex_are_na_safe_and_preserve_int_dtypes():
    """drop_conditions and drop_regex never drop pd.NA/pd.NaT rows or upcast ints to floats."""
    from messy_xlsx.models import SheetConfig
    from messy_xlsx.parsing.parse_plan import compile_parse_plan
    from messy_xlsx.workbook import MessyWorkbook

    df = pd.DataFrame(
        {
            "status": pd.Series(["ok", pd.NA, "void"], dtype="string[pyarrow]"),
            "big_id": pd.Series([1, pd.NA, 3], dtype="Int64"),
            "amount": [1.5, 2.5, 3.5],
            "when": pd.to_datetime(["2024-01-01", pd.NaT, "2024-01-03"]),
        }
    )
    plan = compile_parse_plan(
        SheetConfig(
            auto_detect=False,
            sanitize_column_names=False,
            drop_regex=r"^(?:void|NA|<NA>|NaT|1\.0)$",
            drop_conditions=[{"column": "status", "value": "void"}],
        ),
        None,
        "xlsx",
    )
    out = MessyWorkbook._finish_frame(df.copy(), plan)
    assert len(out) == 2
    assert out["status"].iloc[0] == "ok"
    assert pd.isna(out["status"].iloc[1])
    assert int(out["big_id"].iloc[0]) == 1
    assert pd.isna(out["big_id"].iloc[1])

    # value=None must not destroy all non-null rows on nullable Arrow/Int64 columns
    none_plan = compile_parse_plan(
        SheetConfig(
            auto_detect=False,
            sanitize_column_names=False,
            drop_conditions=[{"column": "status", "value": None}],
        ),
        None,
        "xlsx",
    )
    out_none = MessyWorkbook._finish_frame(df.copy(), none_plan)
    assert len(out_none) == 3

    # Duplicate column names drop matching rows cleanly instead of cell-masking
    dup = pd.DataFrame([["ok", "void", 1], ["ok", "ok", 2]], columns=["status", "status", "v"])
    dup_plan = compile_parse_plan(
        SheetConfig(
            auto_detect=False,
            sanitize_column_names=False,
            drop_conditions=[{"column": "status", "value": "void"}],
        ),
        None,
        "xlsx",
    )
    out_dup = MessyWorkbook._finish_frame(dup.copy(), dup_plan)
    assert len(out_dup) == 1 and out_dup["v"].tolist() == [2]


def test_arrow_dtype_columns_work_across_full_normalization_pipeline():
    """ArrowDtype numeric, string, string_view, and dictionary columns normalize without crashing."""
    from messy_xlsx.normalization import NormalizationPipeline

    df = pd.DataFrame(
        {
            "created_at": pd.Series([45292, 45293], dtype=pd.ArrowDtype(pa.int64())),
            "event_date": pd.Series(["2024-01-01", "2024-01-02"], dtype=pd.ArrowDtype(pa.string())),
            "price": pd.Series(["$1,234.50", "$2,000.00"], dtype=pd.ArrowDtype(pa.string())),
            "label": pd.Series(["  hi  ", "NA"], dtype=pd.ArrowDtype(pa.string())),
            "view_col": pd.Series(["a", "b"], dtype=pd.ArrowDtype(pa.string_view())),
            "dict_col": pd.Series(
                pa.array(["ok", "NA"]).dictionary_encode(),
                dtype=pd.ArrowDtype(pa.dictionary(pa.int32(), pa.string())),
            ),
        }
    )
    res = NormalizationPipeline().normalize(df)
    assert res["created_at"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
    assert res["event_date"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
    assert res["price"].tolist() == pytest.approx([1234.5, 2000.0])
    assert res["label"].iloc[0] == "hi" and pd.isna(res["label"].iloc[1])
    assert pd.isna(res["dict_col"].iloc[1])
    pa.Table.from_pandas(res, preserve_index=False).validate(full=True)
