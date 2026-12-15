"""Unit tests for NormalizationPipeline."""

import pandas as pd

from messy_xlsx.normalization import NormalizationPipeline


class TestNormalizationPipeline:
    """Test normalization pipeline."""

    def test_pipeline_execution(self):
        """Test that all normalization steps execute."""
        pipeline = NormalizationPipeline(decimal_separator=".", thousands_separator=",")

        df = pd.DataFrame({"text": ["  hello  ", "world  "], "amount": ["$1,234.56", "$2,345.67"]})

        result = pipeline.normalize(df)

        expected = pd.DataFrame({"text": ["hello", "world"], "amount": [1234.56, 2345.67]})
        pd.testing.assert_frame_equal(result, expected)

    def test_pipeline_order(self):
        """Padded missing markers must not prevent normalization of the other rows."""
        pipeline = NormalizationPipeline(decimal_separator=".", thousands_separator=",")

        df = pd.DataFrame({"messy": ["  $1,234.56  ", "  NA  ", "  $2,345.67  "]})

        result = pipeline.normalize(df)

        expected = pd.DataFrame({"messy": [1234.56, 2345.67]})
        pd.testing.assert_frame_equal(result, expected)

    def test_empty_dataframe(self):
        """Test handling empty DataFrame."""
        pipeline = NormalizationPipeline()

        df = pd.DataFrame()

        result = pipeline.normalize(df)

        pd.testing.assert_frame_equal(result, pd.DataFrame())

    def test_preserve_column_types(self):
        """Test that appropriate column types are preserved."""
        pipeline = NormalizationPipeline()

        df = pd.DataFrame(
            {"int_col": [1, 2, 3], "float_col": [1.5, 2.5, 3.5], "str_col": ["a", "b", "c"]}
        )

        original = df.copy()
        result = pipeline.normalize(df)
        pd.testing.assert_frame_equal(result, original)
        pd.testing.assert_frame_equal(df, original)

    def test_analysis_reports_semantics_and_conflicts_without_mutating_input(self):
        original = pd.DataFrame(
            {"stock_code": [101, 102], "unit_price": ["1.234,50", "23,46"], "day": [5, 6]}
        )
        snapshot = original.copy()
        analysis = NormalizationPipeline().analyze(original)
        pd.testing.assert_frame_equal(original, snapshot)
        assert (analysis["rows"], analysis["columns"]) == original.shape
        assert analysis["type_hints"] == {
            "stock_code": "VARCHAR",
            "unit_price": "DECIMAL",
            "day": "DECIMAL",
        }
        assert analysis["detected_locale"] == {"decimal_separator": ",", "thousands_separator": "."}
        assert [(w["column"], w["expected"]) for w in analysis["warnings"]] == [
            ("stock_code", "text")
        ]

    def test_skip_steps_keeps_requested_raw_cells_and_applies_other_steps(self):
        pipeline = NormalizationPipeline()
        original = pd.DataFrame(
            {
                "fee": ["1,000", "2,000"],
                "when": ["2024-01-01", "2024-01-02"],
                "note": [" OK ", " NA "],
            }
        )
        skipped = pipeline.normalize(original, skip_steps=["dates", "numbers"])
        pd.testing.assert_frame_equal(skipped[["fee", "when"]], original[["fee", "when"]])
        assert skipped["note"].iloc[0] == "OK"
        assert pd.isna(skipped["note"].iloc[1])
        parsed = pipeline.normalize(original, skip_steps=["whitespace", "missing"])
        pd.testing.assert_series_equal(parsed["note"], original["note"])
        assert parsed["fee"].tolist() == [1000, 2000]
        assert parsed["when"].tolist() == [pd.Timestamp(2024, 1, 1), pd.Timestamp(2024, 1, 2)]
