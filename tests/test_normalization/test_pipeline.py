"""Unit and contract tests for NormalizationPipeline and SheetConfig normalization toggles."""

from __future__ import annotations

import openpyxl
import pandas as pd
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.normalization import NormalizationPipeline

pytestmark = pytest.mark.contract


class TestNormalizationPipeline:
    """Test normalization pipeline ordering, analysis, step skipping, and edge shapes."""

    def test_pipeline_order(self):
        """Padded missing markers must not prevent normalization of the other rows."""
        pipeline = NormalizationPipeline(decimal_separator=".", thousands_separator=",")
        df = pd.DataFrame({"messy": ["  $1,234.56  ", "  NA  ", "  $2,345.67  "]})

        result = pipeline.normalize(df)

        expected = pd.DataFrame({"messy": [1234.56, 2345.67]})
        pd.testing.assert_frame_equal(result, expected)

    def test_empty_dataframe(self):
        """Empty 0x0 DataFrame returns cleanly without error."""
        pipeline = NormalizationPipeline()
        pd.testing.assert_frame_equal(pipeline.normalize(pd.DataFrame()), pd.DataFrame())

    def test_narrow_duplicate_columns_normalize_independently(self):
        """Narrow frames (<64 cols) with duplicate column labels normalize each position cleanly."""
        pipeline = NormalizationPipeline(decimal_separator=".", thousands_separator=",")
        df = pd.DataFrame(
            [["$1,000.00", "  Alpha  "], ["$2,500.50", "Beta"]], columns=["Val", "Val"]
        )
        result = pipeline.normalize(df, semantic_hints={})
        assert result.columns.tolist() == ["Val", "Val"]
        assert result.iloc[:, 0].tolist() == [1000.0, 2500.5]
        assert result.iloc[:, 1].tolist() == ["Alpha", "Beta"]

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


@pytest.mark.parametrize(
    ("config_kwargs", "expected"),
    [
        (
            {},
            {
                "date": [pd.Timestamp(2024, 1, 1)],
                "amount": [1234.56],
                "note": ["hello world"],
            },
        ),
        (
            {"normalize": False, "sanitize_column_names": False},
            {
                "Date": ["2024-01-01"],
                "Amount": ["  $1,234.56  "],
                "Note": ["  hello   world  "],
            },
        ),
        (
            {"normalize_dates": False},
            {"date": ["2024-01-01"], "amount": [1234.56], "note": ["hello world"]},
        ),
        (
            {"normalize_numbers": False},
            {"date": [pd.Timestamp(2024, 1, 1)], "amount": ["$1,234.56"], "note": ["hello world"]},
        ),
        (
            {"normalize_whitespace": False},
            {
                "date": [pd.Timestamp(2024, 1, 1)],
                "amount": [1234.56],
                "note": ["  hello   world  "],
            },
        ),
    ],
)
def test_sheet_config_normalization_toggles(tmp_path, config_kwargs, expected):
    """Each SheetConfig normalization switch independently disables only its own stage."""
    path = tmp_path / "toggles.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Date", "Amount", "Note"])
    ws.append(["2024-01-01", "  $1,234.56  ", "  hello   world  "])
    wb.save(path)
    wb.close()

    with MessyWorkbook(path, sheet_config=SheetConfig(**config_kwargs)) as mwb:
        assert mwb.to_dataframe().to_dict("list") == expected
