"""Compare public normalization results with independently constructed cell values."""

from datetime import date

import pandas as pd
import pytest
from hypothesis import example, given, settings
from hypothesis import strategies as st

from messy_xlsx.normalization import (
    MissingValueHandler,
    NormalizationPipeline,
    NumberNormalizer,
    WhitespaceNormalizer,
)

pytestmark = pytest.mark.contract


@settings(max_examples=30, deadline=None)
@given(
    cents=st.lists(st.integers(-(10**9), 10**9), min_size=1, max_size=12),
    separators=st.sampled_from([(".", ","), (",", "."), (".", "'"), (",", " ")]),
    symbol=st.sampled_from(["", "£", "€", "₹", "$", "CHF", "kr", "zł"]),
)
@example(cents=[-123456, -2], separators=(".", ","), symbol="£")
@example(cents=[123456, 2], separators=(".", "'"), symbol="CHF")
def test_accounting_amounts_round_trip_in_either_order(cents, separators, symbol):
    decimal, group = separators
    rendered = []
    for n in cents:
        whole, remainder = divmod(abs(n), 100)
        digits = f"{whole:,}".replace(",", group)
        amount = f"{symbol}{digits}{decimal}{remainder:02d}"
        rendered.append(f"({amount})" if n < 0 else amount)

    frame = pd.DataFrame({"balance": rendered})
    original = frame.copy()
    normalizer = NumberNormalizer(decimal, group)
    expected = [n / 100 for n in cents]
    for source, amounts in [(frame, expected), (frame.iloc[::-1], expected[::-1])]:
        result = normalizer.normalize(source)
        pd.testing.assert_index_equal(result.index, source.index)
        assert result["balance"].tolist() == pytest.approx(amounts, abs=1e-8)
    pd.testing.assert_frame_equal(frame, original)


@settings(max_examples=20, deadline=None)
@given(
    dates=st.lists(st.dates(date(1901, 1, 1), date(2060, 12, 31)), min_size=1, max_size=10),
    text_hint=st.sampled_from(["VARCHAR(25)", "STRING", "TEXT", "CHAR"]),
)
@example(dates=[date(2024, 1, 31), date(2024, 2, 29)], text_hint="TEXT")
def test_calendar_dates_match_excel_serials_under_european_separators(dates, text_hint):
    serials = [(d - date(1899, 12, 30)).days for d in dates]
    identifiers = [f"{s:018d}" for s in serials]
    frame = pd.DataFrame(
        {
            "dotted": [d.strftime("%d.%m.%Y") for d in dates],
            "iso": [d.isoformat() for d in dates],
            "serial": serials,
            "reference": identifiers,
        }
    )
    original = frame.copy()
    pipeline = NormalizationPipeline(decimal_separator=",", thousands_separator=".")
    result = pipeline.normalize(frame, {"serial": "TIMESTAMP", "reference": text_hint})
    for col in ["dotted", "iso", "serial"]:
        assert result[col].tolist() == [pd.Timestamp(d) for d in dates]
    assert result["reference"].tolist() == identifiers
    pd.testing.assert_frame_equal(frame, original)


@settings(max_examples=40, deadline=None)
@given(
    rows=st.lists(
        st.tuples(
            st.sampled_from(
                [None, "NA", "0", "  ", "", "n/a", "NULL", "?", "-", "absent", "nullify"]
            ),
            st.one_of(st.none(), st.integers(-10, 10)),
            st.one_of(st.none(), st.booleans()),
        ),
        min_size=1,
        max_size=20,
    ),
    extended=st.booleans(),
    blanks=st.booleans(),
    drop_rows=st.booleans(),
    drop_cols=st.booleans(),
)
def test_null_tokens_and_empty_axes_preserve_false_zero_and_duplicate_labels(
    rows, extended, blanks, drop_rows, drop_cols
):
    labels = ["field", "field", "flag"]
    frame = pd.DataFrame(
        rows, index=[i // 2 for i in range(len(rows))], columns=labels, dtype=object
    )
    original = frame.copy()
    missing = {"NA", "n/a", "NULL", "absent"}
    if extended:
        missing.update({"?", "-"})
    if blanks:
        missing.update({"", "  "})
    expected_rows = []
    for text, number, flag in rows:
        row = [None if text in missing else text, number, flag]
        if not drop_rows or any(cell is not None for cell in row):
            expected_rows.append(row)
    expected = pd.DataFrame(expected_rows, columns=labels, dtype=object)
    if drop_cols:
        keep = [i for i in range(len(labels)) if any(row[i] is not None for row in expected_rows)]
        expected = expected.iloc[:, keep]

    handler = MissingValueHandler(
        extra_values=["absent"], use_extended_list=extended, empty_string_as_na=blanks
    )
    result = handler.normalize(frame, drop_empty_rows=drop_rows, drop_empty_cols=drop_cols)
    pd.testing.assert_frame_equal(result, expected)
    pd.testing.assert_frame_equal(frame, original)


@settings(max_examples=30, deadline=None)
@given(
    cells=st.lists(
        st.one_of(
            st.none(),
            st.text(alphabet=" AZ9美é🍏\t\n\r\x1c\x85\xa0\u2007\u2028\u202f\u3000", max_size=40),
        ),
        min_size=1,
        max_size=15,
    ),
    dtype=st.sampled_from([object, "string[python]", "string[pyarrow]"]),
)
def test_whitespace_matches_unicode_split_and_is_idempotent(cells, dtype):
    frame = pd.DataFrame({"note": pd.array(cells, dtype=dtype), "row": range(len(cells))})
    original = frame.copy()
    clean = [" ".join(value.split()) if value is not None else None for value in cells]
    expected = pd.DataFrame({"note": pd.array(clean, dtype=dtype), "row": range(len(cells))})
    normalizer = WhitespaceNormalizer()
    result = normalizer.normalize(frame)
    pd.testing.assert_frame_equal(result, expected)
    pd.testing.assert_frame_equal(normalizer.normalize(result), expected)
    pd.testing.assert_frame_equal(frame, original)


@settings(max_examples=20, deadline=None)
@given(
    name=st.sampled_from(["ID", "Stock Code", "Invoice No.", "ZIP", "itemId", "SKU", "ref"]),
    width=st.integers(2, 24),
    offset=st.sampled_from([0, 2, 50, 100, 2100]),
    digit=st.integers(0, 9),
)
def test_a_padded_token_anywhere_preserves_the_column(name, width, offset, digit):
    values = ["7"] * offset + [str(digit).zfill(width), "42"]
    frame = pd.DataFrame({name: values, "Units": values})
    pipeline = NormalizationPipeline()
    result = pipeline.normalize(frame, semantic_hints={})
    assert result[name].tolist() == values
    assert result["Units"].tolist() == [int(v) for v in values]
    numeric = pipeline.normalize(frame, semantic_hints={name: "INTEGER"})
    assert numeric[name].tolist() == [int(v) for v in values]
