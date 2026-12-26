"""Regression coverage for bounded sampling, string transforms and copy-on-write."""

import numpy as np
import pandas as pd
import pytest

from messy_xlsx.normalization import (
    DateNormalizer,
    MissingValueHandler,
    NormalizationPipeline,
    NumberNormalizer,
    TypeCoercionNormalizer,
    WhitespaceNormalizer,
)

pytestmark = pytest.mark.contract


def test_unchanged_numeric_columns_share_storage_until_written():
    original = pd.DataFrame({"qty": np.arange(4096), "cost": np.arange(4096) / 100})
    result = NormalizationPipeline().normalize(original)

    for col in original:
        assert np.shares_memory(original[col].to_numpy(), result[col].to_numpy())
    result.loc[0, "qty"] = 99
    original.loc[1, "cost"] = 20
    assert original.loc[0, "qty"] == 0
    assert result.loc[1, "cost"] == 0.01


@pytest.mark.parametrize("dtype", ["str", "string[python]", "string[pyarrow]"])
def test_repeated_strings_keep_nulls_order_and_duplicate_index(dtype):
    original = pd.DataFrame(
        {
            "amount": pd.array([" 1,25 ", "(2.50)", "1,2", None] * 1024, dtype=dtype),
            "label": pd.array([" a\u2002\u2007b ", "a  b", "a\nb", None] * 1024, dtype=dtype),
        },
        index=[2, 2, 1, 0] * 1024,
    )
    before = original.copy()
    cleaned = WhitespaceNormalizer().normalize(original)
    parsed = NumberNormalizer().normalize(cleaned)
    pd.testing.assert_frame_equal(original, before)
    pd.testing.assert_index_equal(parsed.index, original.index)
    assert parsed["label"].dtype == original["label"].dtype
    assert parsed["label"].dropna().eq("a b").all()
    assert parsed["label"].isna().equals(original["label"].isna())
    np.testing.assert_allclose(
        parsed["amount"].to_numpy(), [1.25, -2.5, 1.2, np.nan] * 1024, equal_nan=True
    )


def test_late_invalid_number_prevents_partial_conversion():
    original = pd.DataFrame({"amount": [" 1,000 "] * 5000 + ["pending"]})
    pd.testing.assert_frame_equal(NumberNormalizer().normalize(original), original)


def test_late_number_in_object_column_is_preserved_until_type_coercion():
    original = pd.DataFrame(
        {"part": pd.array(["  TX  "] * 1200 + [23, pd.NA, pd.NaT, None], dtype=object)}
    )
    cleaned = WhitespaceNormalizer().normalize(original)
    assert cleaned["part"].iloc[0] == "TX"
    assert cleaned["part"].iloc[1200] == 23

    converted = TypeCoercionNormalizer().normalize(cleaned)
    assert converted["part"].iloc[1200] == "23"
    assert converted["part"].iloc[-3:].isna().all()


@pytest.mark.parametrize("dtype", [object, "str", "string[python]", "string[pyarrow]"])
def test_unicode_spacing_and_preserved_linebreaks(dtype):
    original = pd.DataFrame(
        {"text": pd.array(["a\t\u00a0b\nc", "\u2028\u2009", "\x1c", "", None], dtype=dtype)}
    )
    preserved = WhitespaceNormalizer().normalize(original, preserve_linebreaks=True)
    assert preserved["text"].iloc[0] == "a b\nc"
    collapsed = WhitespaceNormalizer().normalize(original)
    assert collapsed["text"].iloc[0] == "a b c"
    cleaned = MissingValueHandler().normalize(original, drop_empty_rows=False)
    assert cleaned["text"].iloc[1:].isna().all()


def test_sparse_sampling_finds_values_beyond_empty_chunks():
    prefix = [None] * 8500
    original = pd.DataFrame(
        {
            "fee": [*prefix, "0,25", "1,25"],
            "recorded": [*prefix, "2026-03-02", "2026-03-03"],
        }
    )
    result = NormalizationPipeline().normalize(original)
    assert result["fee"].tolist() == [0.25, 1.25]
    assert result["recorded"].tolist() == [pd.Timestamp("2026-03-02"), pd.Timestamp("2026-03-03")]


def test_column_locale_and_normalizer_reuse():
    normalizer = NumberNormalizer()
    first = pd.DataFrame({"eu": ["1.234,56", "0,22"], "us": ["1,234.56", "0.22"]})
    result = normalizer.normalize(first)
    assert result["eu"].tolist() == result["us"].tolist() == [1234.56, 0.22]
    normalizer.normalize(first[["eu"]])
    assert normalizer.normalize(pd.DataFrame({"us": ["1,000"]}))["us"].iloc[0] == 1000


@pytest.mark.parametrize("prefix_length", [60, 4096])
def test_late_dotted_date_survives_column_locale_override(prefix_length):
    mixed = ["1,20"] * prefix_length + ["31.01.2024"]
    original = pd.DataFrame(
        {"usd": ["2.33"] * len(mixed), "eur": mixed, "cost": ["7.50"] * len(mixed)}
    )
    result = NormalizationPipeline().normalize(original)
    assert result["eur"].tolist() == mixed
    assert result["usd"].tolist() == [2.33] * len(mixed)
    assert result["cost"].tolist() == [7.5] * len(mixed)


def test_native_numpy_numbers_are_never_reparsed_with_a_locale():
    original = pd.DataFrame(
        {"amount": pd.array([np.float32(12.5), "2,23", np.int32(900), "3,5"], dtype=object)}
    )
    result = NumberNormalizer(",", ".").normalize(original)
    np.testing.assert_allclose(result["amount"].to_numpy(), [12.5, 2.23, 900, 3.5])


def test_ordinary_text_never_calls_a_date_parser(monkeypatch):
    def unexpected(*args, **kwargs):
        pytest.fail("Date format detection tried to parse a column without years")

    monkeypatch.setattr(pd, "to_datetime", unexpected)
    original = pd.DataFrame({"town": ["Reading", "Birmingham", "Leeds"]})
    pd.testing.assert_frame_equal(DateNormalizer().normalize(original), original)


@pytest.mark.parametrize(
    "values",
    [
        ["9007199254740993", None],
        ["18446744073709551617", "1"],
        [9007199254740993, "3.25"],
        [18446744073709551617, None],
    ],
)
def test_automatic_number_conversion_never_rounds_large_integers(values):
    original = pd.DataFrame({"reference": pd.array(values, dtype=object)})
    parsed = NumberNormalizer().normalize(original)
    pd.testing.assert_frame_equal(parsed, original)


def test_automatic_date_conversion_preserves_a_late_non_date_row():
    original = pd.DataFrame({"date": ["2026-01-12"] * 100 + ["under review"]})
    pd.testing.assert_frame_equal(NormalizationPipeline().normalize(original), original)


def test_automatic_dates_still_accept_known_missing_values_and_blanks():
    dates = ["2026-01-12"] * 100 + ["NA", "  ", "n/a", "absent", "-", None]
    original = pd.DataFrame({"date": dates, "sequence": range(len(dates))})
    pipeline = NormalizationPipeline(
        extra_missing_values=["absent"], use_extended_missing_list=True
    )
    parsed = pipeline.normalize(original)
    assert pd.api.types.is_datetime64_any_dtype(parsed["date"])
    assert parsed["date"].iloc[:100].tolist() == [pd.Timestamp("2026-01-12")] * 100
    assert parsed["date"].iloc[100:].isna().all()


def test_false_date_matches_and_explicit_text_hints():
    original = pd.DataFrame(
        {
            "spend": [150, 250],
            "vendor": [110, 220],
            "pending": [10, 20],
            "end": [45000, 45001],
            "start": [True, True],
            "label": ["2026-01-02", "2026-01-03"],
        }
    )
    result = NormalizationPipeline().normalize(original.drop(columns="label"))
    pd.testing.assert_frame_equal(
        result.drop(columns="end"), original.drop(columns=["label", "end"])
    )
    assert result["end"].tolist() == [pd.Timestamp("2023-03-15"), pd.Timestamp("2023-03-16")]
    result = DateNormalizer().normalize(original, {"label": "STRING"})
    pd.testing.assert_series_equal(result["label"], original["label"])


@pytest.mark.parametrize("dtype", ["str", "string[python]", "string[pyarrow]"])
def test_long_clean_labels_and_a_single_late_dirty_record(dtype):
    labels = [f"Region {i}" for i in range(4096)] + [None]
    normalizer = WhitespaceNormalizer()
    clean = pd.DataFrame({"label": pd.array(labels, dtype=dtype)})
    pd.testing.assert_frame_equal(normalizer.normalize(clean), clean)
    for late in ["  Region  42 ", "Region\u00a042", "\tRegion\u202842\t"]:
        source = pd.DataFrame({"label": pd.array([*labels, late], dtype=dtype)})
        result = normalizer.normalize(source)
        pd.testing.assert_frame_equal(result.iloc[:-1], clean)
        assert result["label"].iat[-1] == "Region 42"
        assert source["label"].iat[-1] == late


@pytest.mark.parametrize("dtype", ["string[pyarrow]", "string[python]", object])
@pytest.mark.parametrize(
    "last",
    ["-9223372036854775808", "9223372036854775807", "18446744073709551615", "+25", None],
)
def test_large_integer_text_stays_exact_and_editable(dtype, last):
    values = [str(i) for i in range(2100)] + [last]
    original = pd.DataFrame(
        {"Qty": pd.array(values, dtype=dtype)},
        index=pd.Index(range(len(values), 0, -1), name="record"),
    )
    expected = pd.DataFrame(
        {"Qty": [int(v) if v is not None else None for v in values]}, index=original.index
    )
    result = NumberNormalizer().normalize(original)
    pd.testing.assert_frame_equal(result, expected, check_exact=True)
    result.iloc[0, 0] = 1
    assert result.iloc[0, 0] == 1
    assert original.iloc[0, 0] == "0"


@pytest.mark.parametrize("token", ["92233720368547758080", "-9223372036854775809", "0xFF", "1-2"])
def test_large_integer_text_with_an_invalid_or_oversized_token_stays_intact(token):
    original = pd.DataFrame({"Qty": [str(i) for i in range(2100)] + [token]})
    pd.testing.assert_frame_equal(NumberNormalizer().normalize(original), original)
