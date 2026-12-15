"""Unit tests for FormatDetector."""

import csv
from io import BytesIO, StringIO
from zipfile import ZipFile

import pytest

from messy_xlsx.detection import FormatDetector
from messy_xlsx.exceptions import FormatError


class TestFormatDetector:
    """Test format detection functionality."""

    def test_detect_xlsx_format(self, sample_xlsx):
        """Test XLSX format detection."""
        detector = FormatDetector()
        info = detector.detect(sample_xlsx)

        assert info.format_type == "xlsx"
        assert info.confidence >= 0.9

    def test_detect_from_path_string(self, sample_xlsx):
        """Test detection works with string path."""
        detector = FormatDetector()
        info = detector.detect(str(sample_xlsx))

        assert info.format_type == "xlsx"

    def test_detect_nonexistent_file(self, tmp_path):
        """Test error handling for nonexistent file."""
        detector = FormatDetector()

        with pytest.raises(FormatError):
            detector.detect(tmp_path / "absent.xlsx")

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
        ("delimiter", "distractor", "expected"), [("\t", ",", "tsv"), (",", "\t", "csv")]
    )
    @pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16"])
    def test_quoted_delimiters_are_data(self, tmp_path, delimiter, distractor, expected, encoding):
        text = StringIO()
        writer = csv.writer(text, delimiter=delimiter, quoting=csv.QUOTE_ALL)
        for name in ("Company", "東京", 'A "quoted" field'):
            writer.writerow([name, distractor.join(["A", "B", "C", "D"])])
        path = tmp_path / "wrong.xlsx"
        path.write_bytes(text.getvalue().encode(encoding))

        detector = FormatDetector()
        info = detector.detect(path)
        assert info == detector.detect(BytesIO(path.read_bytes()))
        assert info.format_type == expected
        assert path.read_bytes().decode(info.encoding).lstrip("\ufeff") == text.getvalue()

    def test_xlsb_rejected_at_workbook_level(self, temp_dir):
        """XLSB format should be detected but rejected with a clear error."""
        # Create a minimal fake .xlsb file (ZIP with xl/workbook.bin)
        xlsb_path = temp_dir / "test.xlsb"
        with ZipFile(xlsb_path, "w") as zf:
            zf.writestr("xl/workbook.bin", b"\x00" * 100)
            zf.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types></Types>')

        # FormatDetector should detect it as xlsb
        detector = FormatDetector()
        info = detector.detect(xlsb_path)
        assert info.format_type == "xlsb"

        # But MessyWorkbook should reject it with a clear error
        from messy_xlsx import MessyWorkbook

        with pytest.raises(FormatError, match=r"XLSB.*not supported"):
            MessyWorkbook(xlsb_path)
