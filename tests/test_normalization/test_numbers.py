"""Unit tests for NumberNormalizer."""

import pandas as pd
import pytest

from messy_xlsx.normalization import NumberNormalizer


class TestNumberNormalizer:
    """Test number normalization functionality."""

    def test_normalize_us_format(self):
        """Test normalizing US number format."""
        normalizer = NumberNormalizer(decimal_separator=".", thousands_separator=",")

        df = pd.DataFrame({"amount": ["1,234.56", "2,345.67", "3,456.78"]})

        result = normalizer.normalize(df)

        assert pd.api.types.is_numeric_dtype(result["amount"])
        assert result["amount"].tolist() == pytest.approx([1234.56, 2345.67, 3456.78])

    def test_normalize_european_format(self):
        """Test normalizing European number format."""
        normalizer = NumberNormalizer(decimal_separator=",", thousands_separator=".")

        df = pd.DataFrame({"amount": ["1.234,56", "2.345,67", "3.456,78"]})

        result = normalizer.normalize(df)

        assert pd.api.types.is_numeric_dtype(result["amount"])
        assert result["amount"].tolist() == pytest.approx([1234.56, 2345.67, 3456.78])

    def test_remove_currency_symbols(self):
        """Test removing currency symbols."""
        normalizer = NumberNormalizer(decimal_separator=".", thousands_separator=",")

        df = pd.DataFrame({"amount": ["$1,234.56", "€2,345.67", "£3,456.78"]})

        result = normalizer.normalize(df)

        assert pd.api.types.is_numeric_dtype(result["amount"])
        assert result["amount"].tolist() == pytest.approx([1234.56, 2345.67, 3456.78])

    def test_accounting_format(self):
        """Test handling accounting format (negative in parentheses)."""
        normalizer = NumberNormalizer(decimal_separator=".", thousands_separator=",")

        df = pd.DataFrame({"amount": ["1,234.56", "(234.56)", "567.89"]})

        result = normalizer.normalize(df)

        assert result["amount"].tolist() == pytest.approx([1234.56, -234.56, 567.89])

    def test_auto_locale_detection(self):
        """Test automatic locale detection."""
        normalizer = NumberNormalizer()  # Auto-detect when None

        df = pd.DataFrame(
            {"us_format": ["1,234.56", "2,345.67"], "eu_format": ["1.234,56", "2.345,67"]}
        )

        result = normalizer.normalize(df)

        for column in df.columns:
            assert pd.api.types.is_numeric_dtype(result[column])
            assert result[column].tolist() == pytest.approx([1234.56, 2345.67])

    def test_preserve_integers(self):
        """Test that integer values are preserved."""
        normalizer = NumberNormalizer(decimal_separator=".", thousands_separator=",")

        df = pd.DataFrame({"count": [100, 200, 300]})

        result = normalizer.normalize(df)

        pd.testing.assert_frame_equal(result, pd.DataFrame({"count": [100, 200, 300]}))

    @pytest.mark.parametrize("grouping", [".", ",", "'", "_", " "])
    def test_explicit_grouping_takes_precedence_over_workbook_default(self, grouping):
        normalizer = NumberNormalizer(thousands_separator=grouping)
        df = pd.DataFrame({"balance": [f"1{grouping}234", f"12{grouping}345{grouping}678"]})
        result = normalizer.normalize(df)
        assert result["balance"].tolist() == [1234, 12345678]


def test_ambiguous_dotted_dates_survive_in_a_mixed_numeric_column():
    mixed = pd.DataFrame({"Values": ["1,23", "2.34", "3,45", "31.12.2025"]})
    pd.testing.assert_frame_equal(NumberNormalizer().normalize(mixed), mixed)
