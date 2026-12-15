"""Generated inputs with expectations derived from the data written to the file."""

import re

import pandas as pd
import pytest
from hypothesis import example, given, settings
from hypothesis import strategies as st

from messy_xlsx import MessyWorkbook, SheetConfig, sanitize_column_name

pytestmark = pytest.mark.contract

# Restrict only what XML 1.0 can represent. Numeric examples below are finite
# and within the precision of the writer. No parser errors count as success.
XML_CHAR = st.one_of(
    st.characters(min_codepoint=0x20, codec="utf-8", exclude_characters="\ufffe\uffff"),
    st.sampled_from(["\t", "\n", "\r"]),
)
TEXT = st.text(XML_CHAR, max_size=80)
COUNTS = st.integers(min_value=1, max_value=100)


@settings(max_examples=18, deadline=None)
@given(height=COUNTS, width=st.integers(1, 50), offset=st.integers(-1000, 1000))
def test_rectangular_data_preserves_order_and_values(literal_workbook, height, width, offset):
    headers = [f"Field {i}" for i in range(width)]
    rows = [[offset + i * width + j for j in range(width)] for i in range(height)]
    source = literal_workbook([headers, *rows])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe()
    expected = pd.DataFrame(rows, columns=[f"field_{i}" for i in range(width)])
    pd.testing.assert_frame_equal(frame, expected, check_exact=True)
    assert source.tell() == 1 and not source.closed


@settings(max_examples=30, deadline=None)
@given(text=TEXT)
@example(text="=1+2")
@example(text="\t Total\n")
@example(text=" ")
@example(text="NA")
@example(text="#N/A")
@example(text="雪\r\nß")
@example(text="A\nB\rC\r\nD & <t>A1</t>")
def test_literal_text_survives_raw_read(literal_workbook, text):
    source = literal_workbook([["Key", "Text"], [3, text], [4, "end"]])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe(config=SheetConfig(auto_detect=False, normalize=False))
        cell = book.get_cell_by_ref("B2")
    assert frame["key"].tolist() == [3, 4]
    if text:
        assert frame["text"].tolist() == [text, "end"]
        assert cell.value == text
    else:
        assert pd.isna(frame.iat[0, 1]) and cell.value is None
    assert not cell.is_formula


@settings(max_examples=22, deadline=None)
@given(
    numbers=st.lists(
        st.floats(width=32, allow_nan=False, allow_infinity=False), min_size=1, max_size=20
    )
)
@example(numbers=[float(2**53), 1.25])
def test_numeric_cells_agree_with_saved_precision(literal_workbook, numbers):
    source = literal_workbook([["Amount"], *[[number] for number in numbers]])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe()
    assert pd.api.types.is_numeric_dtype(frame["amount"])
    assert frame["amount"].tolist() == pytest.approx(numbers, rel=1e-14, abs=0)


@settings(max_examples=25, deadline=None)
@given(
    data=st.lists(
        st.lists(st.one_of(st.none(), st.integers(-100000, 100000), TEXT), max_size=8),
        min_size=1,
        max_size=14,
    )
)
def test_ragged_rows_and_mixed_types_keep_their_coordinates(literal_workbook, data):
    width = max(map(len, data))
    headers = ["Key", *[f"Field {j}" for j in range(width)]]
    rows = [[i, *values] for i, values in enumerate(data)]
    source = literal_workbook([headers, *rows])
    with MessyWorkbook(source) as book:
        frame = book.to_dataframe(
            config=SheetConfig(
                auto_detect=False, include_hidden=True, normalize=False, sanitize_column_names=False
            )
        )
    assert frame.columns.tolist() == headers
    assert frame.shape == (len(rows), len(headers))
    for i, values in enumerate(rows):
        for j in range(len(headers)):
            expected = values[j] if j < len(values) else None
            actual = frame.iat[i, j]
            if expected is None or expected == "":
                assert pd.isna(actual), (i, j)
            else:
                assert actual == expected, (i, j)


@given(name=st.one_of(st.none(), TEXT, st.integers()), limit=st.integers(1, 300))
@example(name=None, limit=1)
@example(name="!!!", limit=3)
def test_sanitizer_respects_requested_length_even_for_fallback_names(name, limit):
    clean = sanitize_column_name(name, max_length=limit)
    assert 1 <= len(clean) <= limit
    assert re.fullmatch("[a-z_][a-z0-9_]*", clean)


@pytest.mark.parametrize(
    "reserved", ["from", "group", "having", "limit", "order", "select", "where"]
)
def test_truncation_cannot_create_a_reserved_word(reserved):
    clean = sanitize_column_name(f"{reserved}Heading", max_length=len(reserved))
    assert clean != reserved
    assert 1 <= len(clean) <= len(reserved)


@settings(max_examples=15, deadline=None)
@given(
    stem=st.text(alphabet="abcdefghijklmnopqrstuvwxyz", min_size=1, max_size=16),
    repetitions=st.integers(2, 7),
    extension=st.sampled_from([0, 295, 302]),
)
def test_duplicate_and_truncated_names_keep_distinct_columns(
    literal_workbook, stem, repetitions, extension
):
    stem += "x" * extension
    labels = [stem, f"{stem}_1", *([stem.upper(), f" {stem} "] * repetitions)]
    values = list(range(len(labels)))
    with MessyWorkbook(literal_workbook([labels, values])) as book:
        frame = book.to_dataframe(config=SheetConfig(auto_detect=False))
        raw = book.to_dataframe(config=SheetConfig(auto_detect=False, sanitize_column_names=False))
    assert raw.columns.tolist() == labels
    assert frame.columns.is_unique
    assert all(re.fullmatch("[a-z_][a-z0-9_]{0,299}", name) for name in frame.columns)
    assert frame.values.tolist() == [values]


@pytest.mark.parametrize("limit", [0, -1])
def test_sanitizer_rejects_impossible_length_limits(limit):
    with pytest.raises(ValueError, match="max_length"):
        sanitize_column_name(None, max_length=limit)
