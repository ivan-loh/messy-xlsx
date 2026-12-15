"""Tests for shared handler utility functions."""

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
from messy_xlsx.utils import cell_ref_to_coords, coords_to_cell_ref, parse_range

pytestmark = pytest.mark.contract


class TestIsFileobj:
    def test_bytesio_is_fileobj(self) -> None:
        assert is_fileobj(BytesIO()) is True

    def test_path_is_not_fileobj(self) -> None:
        assert is_fileobj(Path("test.xlsx")) is False


class TestResetBuffer:
    def test_resets_position(self) -> None:
        buf = BytesIO(b"hello")
        buf.read(3)
        assert buf.tell() == 3
        reset_buffer(buf)
        assert buf.tell() == 0

    def test_no_seek_does_not_raise(self) -> None:
        class NoSeek:
            pass

        reset_buffer(NoSeek())  # should not raise


class TestGetFileDesc:
    def test_stream_description(self) -> None:
        assert get_file_desc(BytesIO()) == "<stream>"

    def test_path_description(self) -> None:
        p = Path("/tmp/test.xlsx")
        assert "test.xlsx" in get_file_desc(p)


class TestReadFileContent:
    def test_reads_all_content(self) -> None:
        buf = BytesIO(b"hello world")
        buf.read(5)  # advance position
        result = read_file_content(buf)
        assert result == b"hello world"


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
