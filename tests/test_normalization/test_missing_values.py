"""Unit tests for MissingValueHandler."""

import numpy as np
import pandas as pd
import pytest

from messy_xlsx.normalization import MissingValueHandler

pytestmark = pytest.mark.contract


class TestMissingValueHandler:
    """Test missing value handling."""

    def test_standardize_na_patterns(self):
        """Test standardizing various NA patterns."""
        handler = MissingValueHandler()

        df = pd.DataFrame({"col": ["NA", "N/A", "null", "NULL", "nil", "NIL", "value"]})

        result = handler.normalize(df, drop_empty_rows=False)

        assert pd.isna(result["col"].iloc[0])
        assert pd.isna(result["col"].iloc[1])
        assert pd.isna(result["col"].iloc[2])
        assert pd.isna(result["col"].iloc[3])
        assert pd.isna(result["col"].iloc[4])
        assert pd.isna(result["col"].iloc[5])
        assert result["col"].iloc[6] == "value"

    def test_extended_missing_values(self):
        """Test extended list with ambiguous values like dash."""
        handler = MissingValueHandler(use_extended_list=True)

        df = pd.DataFrame({"col": ["-", ".", "?", "value"]})

        result = handler.normalize(df, drop_empty_rows=False)

        assert pd.isna(result["col"].iloc[0])  # dash
        assert pd.isna(result["col"].iloc[1])  # dot
        assert pd.isna(result["col"].iloc[2])  # question mark
        assert result["col"].iloc[3] == "value"

    def test_dash_not_converted_by_default(self):
        """Test that dash is NOT converted by default (conservative behavior)."""
        handler = MissingValueHandler()

        df = pd.DataFrame({"col": ["-", "value"]})

        result = handler.normalize(df, drop_empty_rows=False)

        # Dash should remain as-is with default settings
        assert result["col"].iloc[0] == "-"
        assert result["col"].iloc[1] == "value"

    def test_empty_string_handling(self):
        """Test handling empty strings."""
        handler = MissingValueHandler()

        df = pd.DataFrame({"col": ["", "  ", "value"]})

        result = handler.normalize(df, drop_empty_rows=False)

        # Empty strings should be converted to NA
        assert pd.isna(result["col"].iloc[0])
        assert pd.isna(result["col"].iloc[1])

    def test_drop_empty_rows(self):
        """Test dropping rows that are entirely empty."""
        handler = MissingValueHandler()

        df = pd.DataFrame({"a": ["NA", "value", "NA"], "b": ["NA", "data", "NA"]})

        result = handler.normalize(df, drop_empty_rows=True)

        pd.testing.assert_frame_equal(result, pd.DataFrame({"a": ["value"], "b": ["data"]}))

    def test_preserve_zero_values(self):
        """Test that zero values are not treated as missing."""
        handler = MissingValueHandler()

        df = pd.DataFrame({"number": [0, 1, 2]})

        result = handler.normalize(df, drop_empty_rows=False)

        assert result["number"].tolist() == [0, 1, 2]

    def test_none_values(self):
        """Test handling None values."""
        handler = MissingValueHandler()

        df = pd.DataFrame({"col": [None, "value", None]})

        result = handler.normalize(df, drop_empty_rows=False)

        assert pd.isna(result["col"].iloc[0])
        assert pd.isna(result["col"].iloc[2])

    def test_preserve_types_no_mixed_types(self):
        """Test that preserve_types uses None (not float NaN) on object columns."""
        handler = MissingValueHandler(preserve_types=True)

        df = pd.DataFrame({"col": pd.Series(["value", "NA", "another"], dtype=object)})

        result = handler.normalize(df, drop_empty_rows=False)

        assert result["col"].iloc[1] is None
        assert result["col"].tolist() == ["value", None, "another"]

    def test_legacy_mode_uses_nan(self):
        """Test that preserve_types=False uses np.nan on object columns (legacy behavior)."""
        handler = MissingValueHandler(preserve_types=False)

        df = pd.DataFrame({"col": pd.Series(["value", "NA", "another"], dtype=object)})

        result = handler.normalize(df, drop_empty_rows=False)

        # With legacy mode, NA becomes np.nan (a float) rather than None
        assert isinstance(result["col"].iloc[1], float)
        assert np.isnan(result["col"].iloc[1])

    @pytest.mark.parametrize(
        "dtype", ["object", "str", "string[python]", "string[pyarrow]", "category"]
    )
    def test_missing_tokens_replaced_across_string_and_categorical_dtypes(self, dtype):
        """Missing tokens become NA across pandas 3 string/object/categorical dtypes without mutating input."""
        handler = MissingValueHandler(preserve_types=True)
        df = pd.DataFrame({"col": pd.Series(["value", "NA", "another"], dtype=dtype)})
        snapshot = df.copy(deep=True)

        result = handler.normalize(df, drop_empty_rows=False)

        assert result["col"].iloc[0] == "value"
        assert pd.isna(result["col"].iloc[1])
        assert result["col"].iloc[2] == "another"
        pd.testing.assert_frame_equal(df, snapshot)
