"""Unit and contract tests for FormatDetector and binary/delimited sniffers."""

from __future__ import annotations

import csv
from io import BytesIO, StringIO
from zipfile import ZipFile

import pytest

from messy_xlsx import MessyWorkbook
from messy_xlsx.detection.format_detector import (
    FormatDetector,
    excel_content_type,
    is_delimited_table,
)
from messy_xlsx.exceptions import FormatError

pytestmark = pytest.mark.contract


class _CustomReadStream:
    """Minimal seekable stream returning arbitrary payload or raising on read()."""

    def __init__(self, payload=None, *, exc: Exception | None = None):
        self._payload = payload
        self._exc = exc
        self._pos = 0

    def tell(self) -> int:
        return self._pos

    def seek(self, pos: int, whence: int = 0) -> int:
        self._pos = pos
        return self._pos

    def read(self, size: int = -1):
        if self._exc is not None:
            raise self._exc
        return self._payload


class TestFormatDetector:
    """Test format detection, binary signatures, delimited sniffers, and validation."""

    def test_detect_xlsx_from_path_and_string(self, sample_xlsx):
        detector = FormatDetector()
        info_path = detector.detect(sample_xlsx)
        info_str = detector.detect(str(sample_xlsx))

        assert info_path.format_type == "xlsx"
        assert info_path.confidence >= 0.9
        assert info_str == info_path

    def test_detect_nonexistent_and_empty_inputs(self, tmp_path):
        detector = FormatDetector()

        with pytest.raises(FormatError, match="File not found"):
            detector.detect(tmp_path / "absent.xlsx")

        empty_path = tmp_path / "empty.xlsx"
        empty_path.write_bytes(b"")
        with pytest.raises(FormatError, match="File is empty"):
            detector.detect(empty_path)

        with pytest.raises(FormatError, match="File object is empty"):
            detector.detect(BytesIO(b""))

        ok, err = detector.validate(tmp_path / "absent.xlsx")
        assert not ok and "File not found" in (err or "")

    @pytest.mark.parametrize(
        ("entries", "expected", "valid"),
        [
            (["xl/workbook.xml"], "xlsx", (True, None)),
            (["xl/workbook.xml", "xl/vbaProject.bin"], "xlsm", (True, None)),
            (["xl/workbook.bin"], "xlsb", (True, None)),
            (["xl/workbook.xml", "EncryptionInfo"], "xlsx", (False, "File is encrypted")),
            (["word/document.xml"], "unknown", (False, "Unknown file format")),
        ],
    )
    def test_zip_content_overrides_extension_and_preserves_stream(self, entries, expected, valid):
        stream = BytesIO()
        with ZipFile(stream, "w") as package:
            for name in entries:
                package.writestr(name, b"")
        stream.seek(5)
        detector = FormatDetector()

        info = detector.detect(stream, filename="misleading.csv")
        assert info.format_type == expected
        assert info.has_macros == ("xl/vbaProject.bin" in entries)
        assert info.is_encrypted == ("EncryptionInfo" in entries)
        assert info.is_compressed
        assert detector.validate(stream) == valid
        assert stream.tell() == 5
        assert 0 <= info.confidence <= 1

    @pytest.mark.parametrize(
        ("header", "expected_version"),
        [
            (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 32, "OLE2 Compound Document"),
            (b"\x09\x08\x10\x00\x00\x06\x05\x00" + b"\x00" * 32, "XLS_BIFF8"),
            (b"\x09\x08\x08\x00\x00\x06\x05\x00" + b"\x00" * 32, "XLS_BIFF8"),
        ],
    )
    def test_ole2_and_biff8_signatures_detect_as_xls(self, header, expected_version):
        detector = FormatDetector()
        info = detector.detect(BytesIO(header))
        assert info.format_type == "xls"
        assert info.confidence == pytest.approx(0.95)
        assert info.version == expected_version

    def test_corrupted_zip_falls_back_to_extension_on_path_and_unknown_on_stream(self, tmp_path):
        detector = FormatDetector()
        bad_zip_bytes = b"PK\x03\x04not-a-valid-zip-directory"

        bad_path = tmp_path / "broken.xlsx"
        bad_path.write_bytes(bad_zip_bytes)
        path_info = detector.detect(bad_path)
        assert path_info.format_type == "xlsx"
        assert path_info.confidence == pytest.approx(0.5)

        stream_info = detector.detect(BytesIO(bad_zip_bytes), filename="broken.xlsx")
        assert stream_info.format_type == "unknown"
        assert stream_info.confidence == 0.0

    @pytest.mark.parametrize(
        ("filename", "expected_format", "expected_conf"),
        [
            ("report.xlsx", "xlsx", 0.5),
            ("report.xlsm", "xlsm", 0.5),
            ("report.xlsb", "xlsb", 0.5),
            ("report.xls", "xls", 0.5),
            ("report.csv", "csv", 0.5),
            ("report.tsv", "tsv", 0.5),
            ("report.txt", "csv", 0.5),
            ("report.bin", "unknown", 0.0),
            (None, "unknown", 0.0),
        ],
    )
    def test_non_text_binary_falls_back_to_extension_or_unknown(
        self, filename, expected_format, expected_conf
    ):
        detector = FormatDetector()
        binary_blob = bytes(range(0, 64)) * 4  # Low printable ratio -> non-text
        info = detector.detect(BytesIO(binary_blob), filename=filename)
        assert info.format_type == expected_format
        assert info.confidence == pytest.approx(expected_conf)

    @pytest.mark.parametrize(
        ("delimiter", "distractor", "expected"), [("\t", ",", "tsv"), (",", "\t", "csv")]
    )
    @pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16-le", "utf-16-be"])
    def test_quoted_delimiters_are_data(self, tmp_path, delimiter, distractor, expected, encoding):
        text = StringIO()
        writer = csv.writer(text, delimiter=delimiter, quoting=csv.QUOTE_ALL)
        for name in ("Company", "東京", 'A "quoted" field'):
            writer.writerow([name, distractor.join(["A", "B", "C", "D"])])
        path = tmp_path / "wrong.xlsx"
        bom = {"utf-16-le": b"\xff\xfe", "utf-16-be": b"\xfe\xff"}.get(encoding, b"")
        path.write_bytes(bom + text.getvalue().encode(encoding))

        detector = FormatDetector()
        info = detector.detect(path)
        assert info == detector.detect(BytesIO(path.read_bytes()))
        assert info.format_type == expected
        assert path.read_bytes().decode(info.encoding).lstrip("\ufeff") == text.getvalue()

    def test_single_line_text_and_latin1_fallback_encoding(self):
        detector = FormatDetector()
        single = detector.detect(BytesIO(b"only_one_line_no_newline"))
        assert single.format_type == "csv"
        assert single.confidence == pytest.approx(0.5)

        latin1 = b"Name,City\nAlice,M\xe1laga\nBob,Z\xfcrich\n"
        info = detector.detect(BytesIO(latin1))
        assert info.format_type == "csv"
        assert info.encoding == "latin-1"

    def test_read_header_buffer_types_and_error_paths(self, tmp_path, monkeypatch):
        detector = FormatDetector()

        # bytearray and memoryview returns are coerced cleanly
        assert detector.detect(_CustomReadStream(bytearray(b"a,b\n1,2\n"))).format_type == "csv"
        assert detector.detect(_CustomReadStream(memoryview(b"a,b\n1,2\n"))).format_type == "csv"

        # Invalid non-bytes return, PermissionError, OSError on streams wrap as FormatError
        with pytest.raises(FormatError, match="Cannot read from file object"):
            detector.detect(_CustomReadStream("not-bytes"))
        with pytest.raises(FormatError, match="Cannot read from file object"):
            detector.detect(_CustomReadStream(exc=PermissionError("denied")))
        with pytest.raises(FormatError, match="Cannot read from file object"):
            detector.detect(_CustomReadStream(exc=OSError("io failure")))

        # Non-stream invalid input
        with pytest.raises(FormatError, match="Cannot read from file object"):
            detector.detect(12345)  # type: ignore[arg-type]

        # Path-level PermissionError / OSError wrap with path message
        p = tmp_path / "locked.csv"
        p.write_text("a,b\n1,2\n", encoding="utf-8")
        with monkeypatch.context() as mp:
            mp.setattr(
                "pathlib.Path.open",
                lambda *_a, **_kw: (_ for _ in ()).throw(PermissionError("denied")),
            )
            with pytest.raises(FormatError, match="Permission denied"):
                detector.detect(p)
        with monkeypatch.context() as mp:
            mp.setattr(
                "pathlib.Path.open", lambda *_a, **_kw: (_ for _ in ()).throw(OSError("boom"))
            )
            with pytest.raises(FormatError, match="Cannot read file"):
                detector.detect(p)

        # validate() catches unexpected non-FormatError exceptions cleanly
        with monkeypatch.context() as mp:
            mp.setattr(
                detector, "detect", lambda *_a, **_kw: (_ for _ in ()).throw(RuntimeError("boom"))
            )
            ok, err = detector.validate(p)
            assert not ok and "Validation error: boom" in (err or "")

    @pytest.mark.parametrize(
        ("payload", "expected_type", "expected_delimited"),
        [
            (b"a,b,c\n1,2,3\n4,5,6\n", "csv", True),
            (b"<html><table><tr><td>1</td></tr></table></html>", None, False),
            (b'{"a": 1, "b": 2}\n{"a": 3, "b": 4}\n', None, False),
            (b"%PDF-1.7\n1 0 obj\n", None, False),
            (b"single_col\nrow1\nrow2\n", None, False),
            (b"a,b\n1\x00,2\n", None, False),
            (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 16, "xls", False),
            (b"PK\x03\x04" + b"\x00" * 16, "xlsx", False),
        ],
    )
    def test_excel_content_type_and_is_delimited_table(
        self, tmp_path, payload, expected_type, expected_delimited
    ):
        p = tmp_path / "probe.xls"
        p.write_bytes(payload)
        assert excel_content_type(p) == expected_type
        assert is_delimited_table(p) is expected_delimited

    def test_is_delimited_table_handles_samples_larger_than_header_size(self, tmp_path):
        p = tmp_path / "large.xls"
        lines = ["col1,col2,col3"] + [f"row_{i},val_{i},{i}" for i in range(600)]
        p.write_text("\n".join(lines) + "\n", encoding="utf-8")
        assert len(p.read_bytes()) > 8192
        assert is_delimited_table(p) is True

    def test_xlsb_rejected_at_workbook_level(self, temp_dir):
        """XLSB format should be detected but rejected with a clear error."""
        xlsb_path = temp_dir / "test.xlsb"
        with ZipFile(xlsb_path, "w") as zf:
            zf.writestr("xl/workbook.bin", b"\x00" * 100)
            zf.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types></Types>')

        detector = FormatDetector()
        info = detector.detect(xlsb_path)
        assert info.format_type == "xlsb"

        with pytest.raises(FormatError, match=r"XLSB.*not supported"):
            MessyWorkbook(xlsb_path)
