"""Focused contract and edge-case tests for NumberNormalizer."""

from __future__ import annotations

import pandas as pd
import pytest

from messy_xlsx.normalization import NumberNormalizer

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("grouping", [".", ",", "'", "_", " "])
def test_explicit_grouping_takes_precedence_over_workbook_default(grouping):
    normalizer = NumberNormalizer(thousands_separator=grouping)
    df = pd.DataFrame({"balance": [f"1{grouping}234", f"12{grouping}345{grouping}678"]})
    result = normalizer.normalize(df)
    assert result["balance"].tolist() == [1234, 12345678]


def test_ambiguous_dotted_dates_survive_in_a_mixed_numeric_column():
    mixed = pd.DataFrame({"Values": ["1,23", "2.34", "3,45", "31.12.2025"]})
    pd.testing.assert_frame_equal(NumberNormalizer().normalize(mixed), mixed)


def test_number_normalizer_edge_branches_and_non_numeric_guards():
    """Cover non-string dtypes, all-null string columns, negative zero, and non-numeric strings."""
    normalizer = NumberNormalizer(decimal_separator=".", thousands_separator=",")

    assert normalizer._looks_like_numbers(pd.Series(["abc", "def"])) is False
    assert normalizer._looks_like_numbers(pd.Series([None, None], dtype="string")) is False

    df = pd.DataFrame(
        {
            "neg_zero": ["-0.0", "(0.00)", "1.50"],
            "percent": ["12.5%", "50%", "100%"],
            "trailing_sign": ["100-", "200-", "300-"],
            "empty_str": pd.Series([None, None, None], dtype="string"),
            "already_int": [10, 20, 30],
        }
    )
    snapshot = df.copy(deep=True)
    result = normalizer.normalize(df)

    pd.testing.assert_frame_equal(df, snapshot)
    assert result["neg_zero"].tolist() == pytest.approx([0.0, 0.0, 1.5])
    # Percentages and trailing minus remain untouched strings (pinned current contract)
    assert result["percent"].tolist() == ["12.5%", "50%", "100%"]
    assert result["trailing_sign"].tolist() == ["100-", "200-", "300-"]
    assert result["already_int"].tolist() == [10, 20, 30]


def test_three_plus_decimal_numbers_are_not_corrupted_1000x():
    """3+ decimal values and mixed thousands+3-decimal values preserve exact magnitude."""
    # US / auto 3+ decimal floats (leading 0 or 4+ fractional digits)
    df_us = pd.DataFrame(
        {
            "small": ["0.001", "0.125", "0.00001"],
            "pi": ["3.14159", "1.2345", "2.71828"],
            "large": ["1000.001", "2500.125", "1,234.567"],
        }
    )
    res_us = NumberNormalizer().normalize(df_us)
    assert res_us["small"].tolist() == pytest.approx([0.001, 0.125, 0.00001])
    assert res_us["pi"].tolist() == pytest.approx([3.14159, 1.2345, 2.71828])
    assert res_us["large"].tolist() == pytest.approx([1000.001, 2500.125, 1234.567])

    # European 3+ decimal floats
    df_eu = pd.DataFrame(
        {
            "small": ["0,125", "0,001", "0,1254"],
            "grouped": ["1.234,567", "12.345,6789", "1.234.567,891"],
        }
    )
    res_eu = NumberNormalizer().normalize(df_eu)
    assert res_eu["small"].tolist() == pytest.approx([0.125, 0.001, 0.1254])
    assert res_eu["grouped"].tolist() == pytest.approx([1234.567, 12345.6789, 1234567.891])


def test_currency_and_negative_strings_vote_in_locale_detection():
    """Currency symbols, signs, and accounting parentheses participate in locale voting."""
    for col_a in (
        ["€1.234,56", "€2.345,67"],
        ["-1.234,56", "-2.345,67"],
        ["(1.234,56)", "(€2.345,67)"],
    ):
        df = pd.DataFrame({"a": col_a, "b": ["1.234", "2.345"]})
        res = NumberNormalizer().normalize(df)
        assert res["b"].tolist() == [1234, 2345], col_a


def test_non_numeric_dotted_and_decimal_values_not_corrupted_under_de_de():
    """IPs, semver, YYYY.MM.DD, invalid multi-comma strings, and Decimal objects survive de_DE."""
    from decimal import Decimal

    df = pd.DataFrame(
        {
            "ip": ["192.168.1.1", "10.0.0.200"],
            "semver": ["1.2.3", "2.0.100"],
            "ymd": ["2024.01.15", "2024.02.20"],
            "bad_commas": ["1,2,300", "4,5,600"],
            "zero_dot": ["0.001", "0.125"],
            "dec": pd.Series([Decimal("1.50"), Decimal("2.25")], dtype=object),
        }
    )
    eu = NumberNormalizer(decimal_separator=",", thousands_separator=".")
    res = eu.normalize(df)
    assert res["ip"].tolist() == ["192.168.1.1", "10.0.0.200"]
    assert res["semver"].tolist() == ["1.2.3", "2.0.100"]
    assert res["ymd"].tolist() == ["2024.01.15", "2024.02.20"]
    assert res["zero_dot"].tolist() == ["0.001", "0.125"]
    assert res["dec"].tolist() == pytest.approx([1.5, 2.25])

    us = NumberNormalizer(decimal_separator=".", thousands_separator=",")
    res_us = us.normalize(df[["bad_commas"]])
    assert res_us["bad_commas"].tolist() == ["1,2,300", "4,5,600"]
