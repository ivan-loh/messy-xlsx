"""Normalization of synthetic wide sheets with repeated runs and sparse records."""

import pandas as pd
import pyarrow as pa
import pytest

from messy_xlsx.normalization import NormalizationPipeline


@pytest.mark.parametrize("dtype", ["str", "string[python]", "string[pyarrow]", object])
def test_duplicate_labels_and_null_runs_preserve_column_order_and_locale_votes(dtype):
    # The comma-decimal amounts outnumber the dot-decimal amounts, making
    # "2.345" a grouped integer. Counting a repeated run once reverses the vote.
    names = ["euro"] * 80 + ["unused"] * 6 + ["usd", "tax", "units"]
    values = ["1,25"] * 80 + [" NA "] * 6 + ["1.10", "2.22", "2.345"]
    frame = pd.DataFrame(
        [[None] * len(values), values], columns=pd.Index(names, name="field"), dtype=dtype
    )
    snapshot = frame.copy()
    result = NormalizationPipeline().normalize(frame, semantic_hints={})

    pd.testing.assert_index_equal(result.columns, frame.columns.drop("unused"))
    assert result.shape == (1, 83)
    assert result.iloc[0].tolist() == [1.25] * 80 + [1.10, 2.22, 2345]
    result.iloc[0, 0] = 8.25
    assert result.iloc[0, 1] == 1.25
    pd.testing.assert_frame_equal(frame, snapshot)


def test_identical_sparse_values_respect_dates_and_explicit_text_hints():
    names = [f"field_{i}" for i in range(75)] + ["when", "posted_date", "quantity"]
    frame = pd.DataFrame(
        [[None] * len(names)] * 73 + [["045000"] * len(names), ["045001"] * len(names)],
        columns=names,
    )
    hints = {"field_2": "VARCHAR(8)", "when": "TIMESTAMP", "field_74": "TEXT"}
    result = NormalizationPipeline().normalize(frame, semantic_hints=hints)
    assert result.columns.tolist() == names
    for name in names:
        if name in {"when", "posted_date"}:
            assert result[name].tolist() == [pd.Timestamp(2023, 3, 15), pd.Timestamp(2023, 3, 16)]
        elif name in {"field_2", "field_74"}:
            assert result[name].tolist() == ["045000", "045001"]
        else:
            assert result[name].tolist() == [45000, 45001]
    assert pa.Table.from_pandas(result, preserve_index=False).column_names == names


def test_equal_mixed_objects_remain_distinct_when_coerced_to_text():
    frame = pd.DataFrame([["  sample  "] * 80, [True] * 30 + [1] * 20 + [1.0] * 30], dtype=object)
    result = NormalizationPipeline().normalize(frame, semantic_hints={})
    assert result.iloc[0].tolist() == ["sample"] * 80
    assert result.iloc[1].tolist() == ["True"] * 30 + ["1"] * 20 + ["1.0"] * 30


@pytest.mark.parametrize(
    "skip",
    [[], ["missing"], ["whitespace"], ["dates", "numbers"], ["type_coercion"]],
)
def test_wide_pipeline_matches_public_stages_with_skipped_steps(skip):
    columns = [
        ["  NA ", None, " NA "],
        [" 01.02.2024 ", None, " 04.03.2025 "],
        ["  3.200,15 ", None, " 1.000,01 "],
        [" A  B\n C ", None, " X "],
        ["pending", None, 7],
    ]
    frame = pd.DataFrame(
        dict(enumerate(col for col in columns for _ in range(20))),
        index=[3, 3, 1],
    )
    frame.columns = pd.MultiIndex.from_product([["a", "b"], range(50)])
    pipeline = NormalizationPipeline(",", ".", preserve_linebreaks=True)
    expected = frame
    if "whitespace" not in skip:
        expected = pipeline.whitespace.normalize(expected, preserve_linebreaks=True)
    if "missing" not in skip:
        expected = pipeline.missing.normalize(expected)
    if "numbers" not in skip:
        expected = pipeline.numbers.normalize(expected)
    if "dates" not in skip:
        expected = pipeline.dates.normalize(expected)
    if "type_coercion" not in skip:
        expected = pipeline.type_coercion.normalize(expected)
    actual = pipeline.normalize(frame, semantic_hints={}, skip_steps=skip)
    pd.testing.assert_frame_equal(actual, expected)
