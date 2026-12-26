"""Focused unit and boundary tests for internal SourceHandle edge cases."""

from __future__ import annotations

import io

import openpyxl
import pytest

from messy_xlsx import (
    FormatError,
    MessyWorkbook,
    analyze_structure,
    formula_cache_counts,
    read_excel_tables,
)
from messy_xlsx._source import SourceHandle, describe_source

pytestmark = pytest.mark.contract


class _NonSeekableAtOffset:
    """Read-once stream whose tell() reports a non-zero offset."""

    def __init__(self, payload: bytes, offset: int = 4) -> None:
        self._payload = payload
        self._offset = offset

    def seekable(self) -> bool:
        return False

    def tell(self) -> int:
        return self._offset

    def read(self, size: int = -1) -> bytes:
        data = self._payload if size < 0 else self._payload[:size]
        self._payload = self._payload[len(data) :]
        return data


class _BrokenSeekProbe:
    """Stream with broken seekable/tell/seek attributes exercising _probe_seekability fallbacks."""

    def __init__(self, payload: bytes, mode: str) -> None:
        self._payload = payload
        self._mode = mode

    @property
    def name(self):
        if self._mode == "bad_name_attr":
            raise RuntimeError("broken name")
        if self._mode == "bad_fspath":

            class _BadPathLike:
                def __fspath__(self):
                    raise RuntimeError("bad fspath")

            return _BadPathLike()
        return None

    def seekable(self):
        if self._mode == "seekable_raises":
            raise OSError("seekable failed")
        return True

    def tell(self):
        if self._mode == "tell_raises":
            raise OSError("tell failed")
        return 0

    def seek(self, pos: int, whence: int = 0) -> int:
        if self._mode == "seek_raises":
            raise OSError("seek failed")
        return pos

    def read(self, size: int = -1) -> bytes:
        data = self._payload if size < 0 else self._payload[:size]
        self._payload = self._payload[len(data) :]
        return data


class _BadReadableAttr:
    @property
    def read(self):
        raise RuntimeError("boom")


def _make_xlsx_bytes() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Value"])
    ws.append(["Alpha", 10])
    ws.append(["Beta", 20])
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_source_handle_properties_rewind_and_closed_guard(tmp_path):
    path = tmp_path / "sample.bin"
    path.write_bytes(b"abcdef")
    with SourceHandle(path) as h_path:
        assert h_path.is_path is True
        assert h_path.is_stream is False
        assert h_path.is_seekable is True
        assert h_path.caller_owned is False
        assert h_path.owns_stream is False
        assert h_path.identity[0] == "path"
        h_path.rewind()  # Safe no-op on path handles
        with pytest.raises(ValueError, match="does not contain a stream"):
            h_path._require_stream()
    with pytest.raises(ValueError, match="closed"), h_path:
        pass

    buf = io.BytesIO(b"abcdef")
    buf.seek(3)
    with SourceHandle(buf) as h_stream:
        assert h_stream.is_path is False
        assert h_stream.is_stream is True
        assert h_stream.is_seekable is True
        assert h_stream.caller_owned is True
        assert h_stream.owns_stream is False
        assert h_stream.identity == ("stream", id(buf))
        h_stream.rewind()
        assert buf.tell() == 0


def test_non_seekable_stream_nonzero_tell_rejected_and_zero_tell_works_across_apis():
    payload = _make_xlsx_bytes()

    with pytest.raises(ValueError, match="positioned at byte 0"):
        SourceHandle(_NonSeekableAtOffset(payload, offset=4))
    with pytest.raises(FormatError):
        MessyWorkbook(_NonSeekableAtOffset(payload, offset=4))

    # Positioned at byte 0 works cleanly across all public entry points
    for fn in (
        lambda s: read_excel_tables(s)[0].to_dict("list"),
        lambda s: analyze_structure(s).data_end_row,
        lambda s: formula_cache_counts(s),
    ):
        stream = _NonSeekableAtOffset(payload, offset=0)
        assert fn(stream) is not None

    # Persistent cell view on non-seekable stream
    with MessyWorkbook(_NonSeekableAtOffset(payload, offset=0)) as book:
        assert book.get_cell("Sheet", 2, 1).value == "Alpha"


@pytest.mark.parametrize(
    "mode",
    ["seekable_raises", "tell_raises", "seek_raises", "bad_name_attr", "bad_fspath"],
)
def test_probe_seekability_and_stream_name_resilience(mode):
    stream = _BrokenSeekProbe(b"hello", mode)
    with SourceHandle(stream) as handle:
        assert handle.read_bytes() == b"hello"
        if mode in {"seekable_raises", "tell_raises", "seek_raises"}:
            assert handle.was_snapshotted is True
            handle.rewind()  # No-op on snapshotted stream
        if mode in {"bad_name_attr", "bad_fspath"}:
            assert handle.filename_hint is None


def test_describe_source_and_non_callable_seek_attributes():
    assert describe_source(_BadReadableAttr()) == "<source>"

    class _NoSeekStream:
        def read(self, size: int = -1) -> bytes:
            return b"ok"

    with SourceHandle(_NoSeekStream()) as handle:
        assert handle.was_snapshotted is True
        assert handle.read_bytes() == b"ok"

    class _NonCallableSeek:
        tell = 123
        seek = 456

        def read(self, size: int = -1) -> bytes:
            return b"ok"

    with SourceHandle(_NonCallableSeek()) as handle:
        assert handle.was_snapshotted is True
        assert handle.read_bytes() == b"ok"
