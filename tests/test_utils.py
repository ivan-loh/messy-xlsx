"""Contract tests for Excel coordinate/range helpers, column naming, flatten, and legacy handler utils."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pytest
from hypothesis import given
from hypothesis import strategies as st
from openpyxl.utils import get_column_letter, quote_sheetname

from messy_xlsx.parsing.base_handler import (
    get_file_desc,
    is_fileobj,
    read_file_content,
    reset_buffer,
)
from messy_xlsx.utils import (
    BIGQUERY_RESERVED_WORDS,
    cell_ref_to_coords,
    coords_to_cell_ref,
    flatten,
    parse_range,
    sanitize_column_name,
    unique_column_names,
)

pytestmark = pytest.mark.contract


@given(
    row=st.integers(1, 1_048_576),
    col=st.integers(1, 16_384),
    sheet=st.one_of(st.none(), st.text(alphabet="abcXYZ019ü日 !'", min_size=1, max_size=31)),
)
def test_excel_references_cover_full_worksheet(row, col, sheet):
    letters = get_column_letter(col)
    address = coords_to_cell_ref(row, col, sheet)
    assert cell_ref_to_coords(address) == (sheet, row, col)
    prefix = f"{quote_sheetname(sheet)}!" if sheet is not None else ""
    absolute = f"{prefix}${letters.lower()}${row}"
    assert cell_ref_to_coords(absolute) == (sheet, row, col)
    assert parse_range(f"{prefix}A1:${letters}${row}") == (sheet, 1, 1, row, col)


@pytest.mark.parametrize("invalid", ["", "B", "56", "A1:B2", "Book!12", "A-3"])
def test_invalid_cell_reference_raises_value_error(invalid):
    with pytest.raises(ValueError):
        cell_ref_to_coords(invalid)


@pytest.mark.parametrize("invalid", ["A1", "Tab!C3:", "A1:B2:C3", "!"])
def test_invalid_range_raises_value_error(invalid):
    with pytest.raises(ValueError):
        parse_range(invalid)


@given(
    cols=st.lists(
        st.one_of(
            st.none(),
            st.sampled_from(["SELECT", "Order ID", "Order-ID", "order_id_1", "123", "a" * 310]),
            st.text(alphabet="abcABC012 _-/", min_size=0, max_size=20),
        ),
        min_size=1,
        max_size=15,
    ),
    preserve_labels=st.booleans(),
)
def test_unique_column_names_guarantees_uniqueness_and_bigquery_validity(cols, preserve_labels):
    """unique_column_names always returns distinct labels; sanitized mode satisfies BQ naming & idempotency."""
    result = unique_column_names(cols, preserve_labels=preserve_labels)
    assert len(result) == len(cols)
    assert len(set(result)) == len(cols)
    if not preserve_labels:
        for name in result:
            assert 1 <= len(name) <= 300
            assert name not in BIGQUERY_RESERVED_WORDS
        assert unique_column_names(result, preserve_labels=False) == result
    else:
        sanitized = [sanitize_column_name(c) for c in result]
        assert len(set(sanitized)) == len(cols)


def test_flatten_handles_nested_iterables_and_preserves_strings_and_bytes():
    assert flatten([1, [2, (3, 4)], "abc", b"xy", []]) == [1, 2, 3, 4, "abc", b"xy"]
    assert flatten("scalar") == ["scalar"]
    assert flatten(42) == [42]


def test_legacy_base_handler_stream_helpers():
    """Preserve backward compatibility of base_handler stream utility functions."""
    buf = BytesIO(b"hello world")
    assert is_fileobj(buf) is True
    assert is_fileobj(Path("test.xlsx")) is False
    assert get_file_desc(buf) == "<stream>"
    assert "test.xlsx" in get_file_desc(Path("test.xlsx"))

    buf.read(5)
    assert buf.tell() == 5
    reset_buffer(buf)
    assert buf.tell() == 0
    reset_buffer(object())  # no seek attribute -> safe no-op

    buf.read(5)
    assert read_file_content(buf) == b"hello world"
