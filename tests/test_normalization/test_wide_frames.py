"""Normalization of synthetic wide sheets with repeated runs and sparse records."""

import pandas as pd
import pyarrow as pa
import pytest

from messy_xlsx.normalization import NormalizationPipeline

pytestmark = pytest.mark.contract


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


@pytest.mark.parametrize("dtype", ["string[python]", "string[pyarrow]", object])
def test_identical_columns_can_have_different_identifier_rules(dtype):
    labels = ["Batch Size"] * 32 + ["Batch ID"] * 33 + ["Paid", "Tracking Cost"]
    frame = pd.DataFrame([["003"] * len(labels), ["15"] * len(labels)], columns=labels, dtype=dtype)
    for hints in [None, {}]:
        result = NormalizationPipeline().normalize(frame, semantic_hints=hints)
        assert result.columns.tolist() == labels
        assert result.iloc[0].tolist() == [3] * 32 + ["003"] * 33 + [3, 3]
        assert result.iloc[1].tolist() == [15] * 32 + ["15"] * 33 + [15, 15]


def test_wide_identical_columns_resolve_aliases_after_missing_columns_drop(monkeypatch):
    labels = ["Detail"] * 75
    source = pd.DataFrame([["NIL"] * 3 + ["001"] * 72], columns=pd.Index(labels, name="field"))
    pipeline = NormalizationPipeline()
    clean = pipeline.missing.normalize
    convert = pipeline.numbers._normalize_frame
    widths = []

    def count_cleanup(frame):
        widths.append(("cleanup", frame.shape[1]))
        return clean(frame)

    def count_conversion(frame, hints, weights):
        widths.append(("conversion", frame.shape[1]))
        return convert(frame, hints, weights)

    monkeypatch.setattr(pipeline.missing, "normalize", count_cleanup)
    monkeypatch.setattr(pipeline.numbers, "_normalize_frame", count_conversion)
    result = pipeline.normalize(source, semantic_hints={"detail_2": "TEXT"})
    # There are two distinct input runs. The first drops, and one hint
    # splits the surviving run into numeric, text and numeric fields.
    assert widths == [("cleanup", 2), ("conversion", 3)]
    pd.testing.assert_index_equal(result.columns, source.columns[3:])
    assert result.iloc[0].tolist() == [1, 1, "001"] + [1] * 69


@pytest.mark.parametrize("width", [5, 74])
@pytest.mark.parametrize("hint_position", [0, 2])
def test_alias_keys_preserve_original_header_semantics(width, hint_position):
    # The literal "Month" is a calendar component, while appending a suffix
    # would incorrectly turn its integers into candidate Excel serial dates.
    columns = pd.Index(["Month"] * width, name="field")
    source = pd.DataFrame([["001"] * width, ["012"] * width], columns=columns)
    alias = "month" if hint_position == 0 else f"month_{hint_position}"
    result = NormalizationPipeline().normalize(source, semantic_hints={alias: "TEXT"})
    pd.testing.assert_index_equal(result.columns, columns)
    for row, value in enumerate(["001", "012"]):
        expected = [int(value)] * width
        expected[hint_position] = value
        assert result.iloc[row].tolist() == expected


def test_wide_equal_text_runs_stay_on_their_own_side_of_native_numbers():
    text = pd.Series(["001", "002"])
    qty = pd.Series([10, 20])
    cost = pd.Series([2.25, 8.5])
    source = pd.concat([qty, *([text] * 40), cost, *([text] * 40), qty], axis=1)
    source.columns = ["Left", *(["Detail"] * 40), "Cost", *(["Detail"] * 40), "Right"]
    result = NormalizationPipeline().normalize(source, semantic_hints={"detail_40": "TEXT"})
    expected = pd.concat(
        [qty, *([text.astype(int)] * 40), cost, text, *([text.astype(int)] * 39), qty], axis=1
    )
    expected.columns = source.columns
    pd.testing.assert_frame_equal(result, expected, check_exact=True)
