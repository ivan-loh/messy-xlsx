"""File format detection using binary signatures and content analysis."""

# ============================================================================
# Imports
# ============================================================================

import codecs
import csv
import io
import re
import struct
import zipfile
from itertools import islice
from pathlib import Path

from messy_xlsx._source import SourceHandle, SourceInput
from messy_xlsx.exceptions import FormatError
from messy_xlsx.models import FormatInfo

# ============================================================================
# Configuration
# ============================================================================

SIGNATURES = {
    b"PK\x03\x04": "zip_based",
    b"PK\x05\x06": "zip_based",
    b"PK\x07\x08": "zip_based",
    b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1": "ole2",
    b"\x09\x08\x10\x00\x00\x06\x05\x00": "xls_biff8",
    b"\x09\x08\x08\x00\x00\x06\x05\x00": "xls_biff8",
}

HEADER_SIZE = 8192


# ============================================================================
# Format Detector
# ============================================================================


def mask_quoted_fields(sample: str) -> str:
    """Ignore delimiters, doubled quotes and line breaks inside quoted CSV fields."""
    # The bounded sample can end before the closing quote of a valid field.
    return re.sub(r'(^|[,;|\t\r\n])"(?:[^"]|"")*(?:"|\Z)', r'\1""', sample.lstrip("\ufeff"))


def is_delimited_table(source: Path | SourceHandle) -> bool:
    """Require multiple complete records before overriding an Excel extension."""
    return excel_content_type(source) == "csv"


def excel_content_type(source: Path | SourceHandle) -> str | None:
    """Choose a preview reader from the same signatures used for workbook reads."""
    if isinstance(source, SourceHandle):
        with source.open_binary() as stream:
            sample = bytes(stream.read(HEADER_SIZE + 1))
    else:
        with source.open("rb") as stream:
            sample = stream.read(HEADER_SIZE + 1)
    for signature, family in SIGNATURES.items():
        if sample.startswith(signature):
            return "xlsx" if family == "zip_based" else "xls"
    return "csv" if _is_delimited_sample(sample) else None


def _is_delimited_sample(sample: bytes) -> bool:
    encoding = FormatDetector()._detect_encoding(sample)
    try:
        text = codecs.getincrementaldecoder(encoding)().decode(
            sample[:HEADER_SIZE], final=len(sample) <= HEADER_SIZE
        )
    except UnicodeError:
        return False
    if "\x00" in text or text.lstrip("\ufeff").lstrip().startswith(("<", "{", "[", "%PDF")):
        return False
    # A bounded read can cut a quoted field or a record in half.
    if len(sample) > HEADER_SIZE:
        text = text[: max(text.rfind("\r"), text.rfind("\n")) + 1]
    for delimiter in (",", "\t", ";", "|"):
        try:
            rows = csv.reader(io.StringIO(text), delimiter=delimiter, strict=True)
            widths = [len(row) for row in islice(rows, 10) if row]
        except csv.Error:
            continue
        if len(widths) >= 2 and widths[0] > 1 and len(set(widths)) == 1:
            return True
    return False


def _ole2_next_sector(
    stream: object, sector: int, sector_size: int, fat_sectors: list[int], fat_per_sector: int
) -> int:
    fat_idx, offset_in_fat = divmod(sector, fat_per_sector)
    if fat_idx >= len(fat_sectors):
        return 0xFFFFFFFE
    fat_offset = (fat_sectors[fat_idx] + 1) * sector_size + offset_in_fat * 4
    stream.seek(fat_offset)  # type: ignore[attr-defined]
    raw = bytes(stream.read(4))  # type: ignore[attr-defined]
    if len(raw) < 4:
        return 0xFFFFFFFE
    return int(struct.unpack("<I", raw)[0])


def _scan_ole2_directory(
    stream: object,
    sector_size: int,
    dir_sector: int,
    fat_sectors: list[int],
    fat_per_sector: int,
) -> bool:
    """Follow at most 128 CFB directory sectors looking for an EncryptionInfo stream."""
    visited: set[int] = set()
    sector = dir_sector
    while sector < 0xFFFFFFFC and sector not in visited and len(visited) < 128:
        visited.add(sector)
        stream.seek((sector + 1) * sector_size)  # type: ignore[attr-defined]
        block = bytes(stream.read(sector_size))  # type: ignore[attr-defined]
        if len(block) < 128:
            break
        for pos in range(0, len(block) - 127, 128):
            obj_type = block[pos + 66]
            name_len = struct.unpack_from("<H", block, pos + 64)[0]
            if obj_type == 2 and 2 <= name_len <= 64:
                name = block[pos : pos + name_len - 2].decode("utf-16-le", errors="ignore")
                if name.casefold() == "encryptioninfo":
                    return True
        sector = _ole2_next_sector(stream, sector, sector_size, fat_sectors, fat_per_sector)
    return False


class FormatDetector:
    """Detect file format using binary signatures and content analysis."""

    _accepts_source_handle = True

    def detect(
        self,
        file_or_path: SourceInput | SourceHandle,
        filename: str | None = None,
    ) -> FormatInfo:
        """Detect file format from path or file-like object.

        Args:
            file_or_path: Path to file or file-like object (BytesIO, etc.)
            filename: Optional filename hint for extension-based detection when using file-like objects
        """
        owns_handle = not isinstance(file_or_path, SourceHandle)
        try:
            handle = SourceHandle.coerce(file_or_path, filename=filename)
        except Exception as e:
            raise FormatError(
                f"Cannot read from file object: {e}",
                file_path=filename or "<stream>",
            ) from e

        try:
            return self._detect_from_handle(handle)
        finally:
            if owns_handle:
                handle.close()

    def _detect_from_handle(self, handle: SourceHandle) -> FormatInfo:
        """Detect a format through a repeatable source handle."""
        file_path = handle.path
        if file_path is not None and not file_path.exists():
            raise FormatError(f"File not found: {file_path}", file_path=str(file_path))

        header = self._read_header(handle)
        if not header:
            if file_path is not None:
                raise FormatError(f"File is empty: {file_path}", file_path=str(file_path))
            raise FormatError("File object is empty", file_path=handle.description)

        for signature, format_family in SIGNATURES.items():
            if header.startswith(signature):
                return self._analyze_format_family(handle, format_family)

        if self._is_text_based(header):
            return self._analyze_text_format_from_bytes(header, handle.filename_hint)

        extension_source = file_path
        if extension_source is None and handle.filename_hint:
            extension_source = Path(handle.filename_hint)
        if extension_source is not None:
            return self._detect_from_extension(extension_source)

        return FormatInfo(format_type="unknown", confidence=0.0)

    def _read_header(self, handle: SourceHandle) -> bytes:
        """Read a bounded header while preserving a caller stream's position."""
        try:
            with handle.open_binary() as stream:
                header = stream.read(HEADER_SIZE)
            if isinstance(header, bytes):
                return header
            if isinstance(header, (bytearray, memoryview)):
                return bytes(header)
            raise TypeError(
                "Binary source read() must return bytes, bytearray, or memoryview; "
                f"got {type(header).__name__}"
            )
        except PermissionError as e:
            if handle.path is not None:
                raise FormatError(
                    f"Permission denied: {handle.path}",
                    file_path=str(handle.path),
                ) from e
            raise FormatError(
                f"Cannot read from file object: {e}",
                file_path=handle.description,
            ) from e
        except OSError as e:
            if handle.path is not None:
                raise FormatError(
                    f"Cannot read file: {handle.path}",
                    file_path=str(handle.path),
                ) from e
            raise FormatError(
                f"Cannot read from file object: {e}",
                file_path=handle.description,
            ) from e
        except Exception as e:
            raise FormatError(
                f"Cannot read from file object: {e}",
                file_path=handle.description,
            ) from e

    def _analyze_format_family(
        self,
        handle: SourceHandle,
        format_family: str,
    ) -> FormatInfo:
        """Analyze a signature family through the source handle."""
        if format_family == "zip_based":
            return self._analyze_zip_format(handle)
        if format_family == "ole2":
            if self._ole2_has_encryption_info(handle):
                return FormatInfo(
                    format_type="xlsx",
                    confidence=0.95,
                    version="Encrypted Office Open XML",
                    is_encrypted=True,
                )
            return FormatInfo(format_type="xls", confidence=0.95, version="OLE2 Compound Document")
        if format_family.startswith("xls_biff"):
            return FormatInfo(format_type="xls", confidence=0.95, version=format_family.upper())
        return FormatInfo(format_type="unknown", confidence=0.0)

    @staticmethod
    def _ole2_has_encryption_info(handle: SourceHandle) -> bool:
        """Inspect OLE2 CFB directory entries for MS-OFFCRYPTO EncryptionInfo stream."""
        try:
            with handle.open_binary() as stream:
                header = bytes(stream.read(512))
                if len(header) < 512:
                    return False
                byte_order, sector_shift = struct.unpack_from("<HH", header, 28)
                if byte_order != 0xFFFE or sector_shift not in (9, 12):
                    return False
                sector_size = 1 << sector_shift
                dir_sector = struct.unpack_from("<I", header, 48)[0]
                difat = struct.unpack_from("<109I", header, 76)
                fat_sectors = [s for s in difat if s < 0xFFFFFFFC]
                if not fat_sectors:
                    return False
                fat_per_sector = sector_size // 4
                return _scan_ole2_directory(
                    stream, sector_size, dir_sector, fat_sectors, fat_per_sector
                )
        except (OSError, ValueError, struct.error):
            return False

    def _analyze_zip_format(self, handle: SourceHandle) -> FormatInfo:
        """Analyze a ZIP-based source without sharing its cursor."""
        try:
            with handle.open_binary() as stream, zipfile.ZipFile(stream, "r") as archive:
                filelist = set(archive.namelist())

                if "xl/workbook.xml" in filelist:
                    has_macros = "xl/vbaProject.bin" in filelist
                    is_encrypted = "EncryptionInfo" in filelist

                    return FormatInfo(
                        format_type="xlsm" if has_macros else "xlsx",
                        confidence=0.95,
                        version="Office Open XML",
                        has_macros=has_macros,
                        is_encrypted=is_encrypted,
                        is_compressed=True,
                    )

                if "xl/workbook.bin" in filelist:
                    has_macros = "xl/vbaProject.bin" in filelist

                    return FormatInfo(
                        format_type="xlsb",
                        confidence=0.95,
                        version="Excel Binary",
                        has_macros=has_macros,
                        is_compressed=True,
                    )

                return FormatInfo(
                    format_type="unknown",
                    confidence=0.3,
                    version="ZIP archive (not Excel)",
                    is_compressed=True,
                )

        except zipfile.BadZipFile:
            if handle.path is not None:
                return self._detect_from_extension(handle.path)
            return FormatInfo(format_type="unknown", confidence=0.0)

    def _analyze_text_format_from_bytes(self, header: bytes, filename: str | None) -> FormatInfo:
        """Analyze text-based format from bytes."""
        encoding = self._detect_encoding(header)
        text_sample = header.decode(encoding, errors="ignore")

        text_sample = mask_quoted_fields(text_sample)
        lines = [line for line in text_sample.split("\n")[:10] if line.strip()]

        if len(lines) < 2:
            return FormatInfo(format_type="csv", confidence=0.5, encoding=encoding)

        delimiter, confidence = self._detect_delimiter(lines)
        format_type = "tsv" if delimiter == "\t" else "csv"
        return FormatInfo(format_type=format_type, confidence=confidence, encoding=encoding)

    def _is_text_based(self, header: bytes) -> bool:
        """Check if file appears to be text-based."""
        if header.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE, codecs.BOM_UTF8)):
            return True
        sample = header[:1000]

        if not sample:
            return False

        try:
            text = codecs.getincrementaldecoder("utf-8")().decode(sample, final=False)
        except UnicodeDecodeError:
            text = sample.decode("ascii", errors="replace")
        printable = sum((c.isprintable() and c != "\ufffd") or c in "\n\r\t" for c in text)
        return printable > 0.8 * len(text)

    def _detect_delimiter(self, lines: list[str]) -> tuple[str, float]:
        """Detect CSV delimiter from sample lines."""
        delimiters = [",", "\t", ";", "|"]
        best_delimiter = ","
        best_score = 0.0

        for delim in delimiters:
            counts = [line.count(delim) for line in lines if line]

            if not counts or counts[0] == 0:
                continue

            avg_count = sum(counts) / len(counts)
            if len(counts) > 1:
                variance = sum((c - avg_count) ** 2 for c in counts) / len(counts)
            else:
                variance = 0

            score = avg_count / (variance + 1)

            if score > best_score:
                best_score = score
                best_delimiter = delim

        confidence = min(0.9, 0.5 + best_score / 20)

        return best_delimiter, confidence

    def _detect_encoding(self, header: bytes) -> str:
        """Detect text encoding from header bytes."""
        if header.startswith(b"\xef\xbb\xbf"):
            return "utf-8-sig"
        if header.startswith(b"\xff\xfe"):
            return "utf-16-le"
        if header.startswith(b"\xfe\xff"):
            return "utf-16-be"

        try:
            codecs.getincrementaldecoder("utf-8")().decode(header, final=False)
            return "utf-8"
        except UnicodeDecodeError:
            pass

        return "latin-1"

    def _detect_from_extension(self, file_path: Path) -> FormatInfo:
        """Fall back to extension-based detection."""
        ext = file_path.suffix.lower()

        extension_map = {
            ".xlsx": ("xlsx", "Office Open XML"),
            ".xlsm": ("xlsm", "Office Open XML with Macros"),
            ".xlsb": ("xlsb", "Excel Binary"),
            ".xls": ("xls", "Legacy Excel"),
            ".csv": ("csv", "Comma-Separated Values"),
            ".tsv": ("tsv", "Tab-Separated Values"),
            ".txt": ("csv", "Text file (assumed CSV)"),
        }

        if ext in extension_map:
            format_type, version = extension_map[ext]
            return FormatInfo(format_type=format_type, confidence=0.5, version=version)

        return FormatInfo(format_type="unknown", confidence=0.0)

    def validate(
        self,
        file_path: SourceInput | SourceHandle,
    ) -> tuple[bool, str | None]:
        """Validate that a file can be parsed."""
        try:
            info = self.detect(file_path)

            if info.format_type == "unknown":
                return False, "Unknown file format"

            if info.is_encrypted:
                return False, "File is encrypted"

            return True, None

        except FormatError as e:
            return False, str(e)
        except Exception as e:
            return False, f"Validation error: {e}"
