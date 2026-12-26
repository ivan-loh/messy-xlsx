"""CSV/TSV file handler with intelligent dialect detection."""

# ============================================================================
# Imports
# ============================================================================

import codecs
import csv
import io
import logging
import re
from collections.abc import Iterator
from itertools import islice
from pathlib import Path
from statistics import mode
from typing import BinaryIO

import pandas as pd

from messy_xlsx._source import SourceHandle
from messy_xlsx.detection.format_detector import mask_quoted_fields
from messy_xlsx.exceptions import FormatError
from messy_xlsx.normalization._columns import resolve_hints
from messy_xlsx.parsing.base_handler import (
    FileSource,
    FormatHandler,
    ParseOptions,
)

logger = logging.getLogger(__name__)

# ============================================================================
# Config
# ============================================================================

DEFAULT_NA_VALUES = ["", "NA", "N/A", "n/a", "null", "NULL", "None", "#N/A"]

ENCODING_FALLBACKS = ["windows-1252", "latin-1"]

METADATA_PATTERNS = [
    r"(?i)printed\s*(date)?",
    r"(?i)\breport(?:\s*(?:date|name|:)|\s*$)",
    r"(?i)generated\s*(on|at|:)?",
    r"(?i)exported",
    r"(?i)^date\s*:",
    r"(?i)^\w+\s*:\s*\d{1,2}[/-]\d{1,2}[/-]\d{2,4}",
]


# ============================================================================
# Header Detection
# ============================================================================


_NO_SPLIT = (None, "\x00")


def _iter_single_column_records(text: str) -> Iterator[list[str]]:
    """Split RFC-4180 single-column records only on unquoted line breaks, preserving NULs."""
    buf: list[str] = []
    in_quotes = False
    quoted = False
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if in_quotes:
            if ch == '"':
                if i + 1 < n and text[i + 1] == '"':
                    buf.append('"')
                    i += 2
                    continue
                in_quotes = False
            else:
                buf.append(ch)
            i += 1
            continue
        if ch == '"' and not buf and not quoted:
            in_quotes = True
            quoted = True
            i += 1
        elif ch in ("\r", "\n"):
            if ch == "\r" and i + 1 < n and text[i + 1] == "\n":
                i += 2
            else:
                i += 1
            yield ["".join(buf)] if (buf or quoted) else []
            buf.clear()
            quoted = False
        else:
            buf.append(ch)
            i += 1
    if buf or quoted:
        yield ["".join(buf)]


def _single_column_as_comma_csv(text: str) -> io.StringIO:
    """Re-encode single-column records as RFC-4180 comma CSV so pandas preserves embedded NULs."""
    out = io.StringIO()
    for row in _iter_single_column_records(text):
        if not row:
            out.write("\n")
            continue
        val = row[0]
        if val == "" or any(c in val for c in (",", '"', "\r", "\n")):
            out.write('"' + val.replace('"', '""') + '"\n')
        else:
            out.write(val + "\n")
    out.seek(0)
    return out


class MetadataRowDetector:
    """Identify report preambles without forcing ragged rows into a DataFrame."""

    def detect_skip_rows(
        self,
        file_path: str | Path | BinaryIO,
        encoding: str,
        delimiter: str | None,
        max_check: int = 15,
    ) -> int:
        """Read a bounded sample of CSV records and count leading metadata rows."""
        sample = self.read_sample(file_path, encoding)
        return self.detect_skip_rows_from_text(sample, delimiter, max_check)

    @staticmethod
    def read_sample(file_path: str | Path | BinaryIO, encoding: str) -> str:
        """Share a bounded sample between preamble detection and text hints."""
        try:
            if isinstance(file_path, (str, Path)):
                with open(file_path, encoding=encoding, newline="") as stream:
                    return stream.read(65536)
            decoder = codecs.getincrementaldecoder(encoding)()
            return decoder.decode(file_path.read(65536), final=False)
        except (UnicodeDecodeError, ValueError, OSError) as exc:
            logger.debug("Cannot sample CSV metadata: %s", exc)
            return ""

    def detect_skip_rows_from_text(
        self,
        text_data: str,
        delimiter: str | None,
        max_check: int = 15,
    ) -> int:
        """Compare leading records with the typical number of populated fields."""
        try:
            if delimiter in _NO_SPLIT:
                rows = list(islice(_iter_single_column_records(text_data), max_check))
            else:
                with io.StringIO(text_data) as stream:
                    rows = list(islice(csv.reader(stream, delimiter=delimiter), max_check))
        except (csv.Error, ValueError) as exc:
            logger.debug("Cannot read CSV metadata: %s", exc)
            return 0

        if len(rows) < 3:
            return 0
        counts = [sum(bool(value.strip()) for value in row) for row in rows]
        typical = [n for n in counts[2:10] if n]
        if not typical:
            return 0

        typical_width = mode(typical)
        for idx, row in enumerate(rows[:6]):
            if not counts[idx]:
                continue
            # A full header may legitimately contain "Report Date" or
            # "Printed Qty". Require evidence that it is a preamble.
            text = " ".join(row).strip()
            banner = counts[idx] == 1 and any(re.search(p, text) for p in METADATA_PATTERNS)
            if banner and (typical_width > 1 or ":" in text):
                continue
            if len(row) < typical_width and counts[idx] == 1:
                continue
            return idx
        return 0


def _sample_header(sample: str, delimiter: str | None, skip_rows: int) -> list[str] | None:
    """Use the sampled header only when its pandas labels are unambiguous."""
    try:
        cleaned = sample.lstrip("\ufeff")
        if delimiter in _NO_SPLIT:
            records = _iter_single_column_records(cleaned)
            header = next(islice(records, skip_rows, None), None)
            if not header or next(records, None) is None:
                return None
            return header if header[0].strip() else None
        with io.StringIO(cleaned, newline="") as stream:
            rows = csv.reader(stream, delimiter=delimiter, strict=True)
            header = next(islice(rows, skip_rows, None), None)
            if not header or not stream.read(1):
                return None
            if len(set(header)) != len(header) or not all(name.strip() for name in header):
                return None
            return header
    except (csv.Error, ValueError):
        return None


def csv_text_targets(labels: list[str], options: ParseOptions) -> tuple[str, ...]:
    """Resolve text hints while respecting literal non-text overrides."""
    hints = dict.fromkeys(options._csv_hint_names, "")
    hints.update(dict.fromkeys(options.csv_text_columns, "TEXT"))
    return tuple(
        name
        for name, hint in zip(labels, resolve_hints(labels, hints), strict=True)
        if hint == "TEXT"
    )


# ============================================================================
# Core
# ============================================================================


class CSVHandler(FormatHandler):
    """Handler for CSV and TSV files."""

    _accepts_source_handle = True

    def can_handle(self, format_type: str) -> bool:
        """Check if this handler can process the format."""
        return format_type in ("csv", "tsv", "txt")

    def __init__(self) -> None:
        """Initialize handler with metadata detector."""
        self._detector = MetadataRowDetector()

    def parse(
        self,
        file_source: FileSource | SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Parse CSV/TSV file to DataFrame."""
        source = SourceHandle.coerce(file_source)
        try:
            return self._parse_source(source, options)
        finally:
            if source is not file_source:
                source.close()

    def _parse_source(
        self,
        source: SourceHandle,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Parse from one repeatable source handle."""
        if source.path is None:
            with source.open_binary() as stream:
                sample = bytes(stream.read(10_000))
            encoding = self._detect_encoding_from_bytes(sample, options.encoding)
            delimiter = self._detect_delimiter_from_bytes(sample, encoding, options.skip_rows)
        else:
            encoding = self._detect_encoding(source.path, options.encoding)
            delimiter = self._detect_delimiter(source.path, encoding, options.skip_rows)
        if options.skip_rows and delimiter is None:
            # A long preamble can fill the entire dialect sample. Retry at
            # the requested offset before assuming a single-column export.
            with source.open_binary() as stream:
                reader = codecs.getreader(encoding)(stream, "ignore")
                for _ in range(options.skip_rows):
                    while (line := reader.readline(8192)) and not line.endswith(("\r", "\n")):
                        continue
                    if not line:
                        break
                if remaining := reader.read(8192):
                    delimiter = self._detect_delimiter_from_text(remaining)

        # Rewind for each pass. Let pandas decode buffered chunks rather than
        # holding both a full decoded string and a StringIO copy of the CSV.
        for candidate in dict.fromkeys([encoding, *ENCODING_FALLBACKS]):
            try:
                df = self._read_csv(source, options, candidate, delimiter)
                break
            except UnicodeDecodeError:
                continue
            except Exception as exc:
                raise FormatError(
                    f"Cannot parse CSV file: {exc}",
                    file_path=source.description,
                    detected_format="csv",
                ) from exc
        else:
            raise FormatError(
                "Cannot read CSV with any encoding",
                file_path=source.description,
                detected_format="csv",
            )

        if options.header_rows > 1 or (options._raw_csv and options.header_rows):
            if len(df) < options.header_rows:
                raise FormatError(
                    "CSV has fewer rows than requested headers", file_path=source.description
                )
            df, columns = self._generate_column_names(df, options.header_rows)
            df.columns = columns
            df = df.reset_index(drop=True)
        elif options.header_rows == 0:
            df.columns = [f"col_{i}" for i in range(len(df.columns))]

        if options.max_rows is not None:
            df = df.iloc[: options.max_rows]
        return df

    def _read_csv(
        self,
        source: SourceHandle,
        options: ParseOptions,
        encoding: str,
        delimiter: str | None,
    ) -> pd.DataFrame:
        no_split = delimiter in _NO_SPLIT
        csv_delim = "," if no_split else delimiter
        assert csv_delim is not None
        skip_rows = options.skip_rows
        detect_header = options.auto_detect_header and skip_rows == 0
        sample = ""
        if (
            detect_header
            or options._raw_csv
            or (options.csv_text_columns and options.header_rows == 1)
        ):
            with source.open_backend() as backend:
                sample = self._detector.read_sample(backend, encoding)
        if detect_header:
            skip_rows = self._detector.detect_skip_rows_from_text(sample, delimiter)

        def open_input() -> object:
            if no_split:
                raw_text = source.read_bytes().decode(encoding)
                return _single_column_as_comma_csv(raw_text)
            return source.open_backend()

        # pandas does not support nrows and skipfooter in the same call.
        limit = None if options.skip_footer else options.max_rows
        if limit is not None and (options.header_rows > 1 or options._raw_csv):
            limit += options.header_rows

        dtype: type[str] | dict[str, type[str]] | None = None
        if (
            options._raw_csv
            or not options.infer_csv_numbers
            or (options.csv_text_columns and options.header_rows != 1)
        ):
            dtype = str
        elif options.csv_text_columns:
            labels = _sample_header(sample, delimiter, skip_rows)
            if labels is None:
                with open_input() as backend:  # type: ignore[attr-defined]
                    labels = pd.read_csv(
                        backend,
                        encoding=None if no_split else encoding,
                        delimiter=csv_delim,
                        skiprows=skip_rows,
                        nrows=0,
                        engine="python" if options.skip_footer else "c",
                    ).columns.tolist()
            dtype = dict.fromkeys(csv_text_targets(labels, options), str)

        names = None
        if options._raw_csv:
            # Probe up to 15 records after skip_rows so a 1-cell banner line
            # does not truncate multi-column rows beneath it.
            width = self._probe_raw_width(sample, delimiter, skip_rows)
            if width <= 0:
                with open_input() as backend:  # type: ignore[attr-defined]
                    first = pd.read_csv(
                        backend,
                        encoding=None if no_split else encoding,
                        delimiter=csv_delim,
                        skiprows=skip_rows,
                        header=None,
                        nrows=1,
                        dtype=str,
                    )
                width = first.shape[1]
            names = range(width)

        grouped = options._csv_grouped_dots and not options._raw_csv
        skip_footer = 0 if grouped else options.skip_footer
        header = 0 if options.header_rows == 1 and not options._raw_csv else None
        if grouped and options.skip_footer:
            with (
                open_input() as backend,  # type: ignore[attr-defined]
                pd.read_csv(
                    backend,
                    encoding=None if no_split else encoding,
                    delimiter=csv_delim,
                    skiprows=skip_rows,
                    header=header,
                    usecols=[0],
                    dtype=str,
                    chunksize=65536,
                ) as chunks,
            ):
                limit = max(0, sum(len(chunk) for chunk in chunks) - options.skip_footer)
        with open_input() as backend:  # type: ignore[attr-defined]
            return pd.read_csv(
                backend,
                names=names,
                encoding=None if no_split else encoding,
                delimiter=csv_delim,
                decimal="," if grouped else ".",
                skiprows=skip_rows,
                skipfooter=skip_footer,
                nrows=limit,
                na_values=[""] if options._raw_csv else options.na_values or DEFAULT_NA_VALUES,
                keep_default_na=not options._raw_csv,
                skip_blank_lines=not options._raw_csv,
                dtype=dtype,
                index_col=False,
                header=header,
                engine="python" if skip_footer else "c",
                on_bad_lines="warn",
            )

    @staticmethod
    def _probe_raw_width(sample: str, delimiter: str | None, skip_rows: int) -> int:
        """Compute maximum column width across the first 15 records after skip_rows."""
        if not sample:
            return 0
        if delimiter in _NO_SPLIT:
            return 1
        try:
            with io.StringIO(sample.lstrip("\ufeff"), newline="") as stream:
                rows = list(
                    islice(csv.reader(stream, delimiter=delimiter), skip_rows, skip_rows + 15)
                )
            return max((len(r) for r in rows if r), default=0)
        except (csv.Error, ValueError):
            return 0

    def _detect_encoding(self, file_path: Path, default: str) -> str:
        """Detect file encoding."""
        try:
            with open(file_path, "rb") as f:
                raw_data = f.read(10000)
        except OSError:
            return default

        return self._detect_encoding_from_bytes(raw_data, default)

    def _detect_encoding_from_bytes(self, raw_data: bytes, default: str) -> str:
        """Detect encoding from raw bytes."""
        if not raw_data:
            return default

        if raw_data.startswith(b"\xef\xbb\xbf"):
            return "utf-8-sig"
        if raw_data.startswith(b"\xff\xfe"):
            return "utf-16-le"
        if raw_data.startswith(b"\xfe\xff"):
            return "utf-16-be"

        if default and codecs.lookup(default).name != "utf-8":
            return default
        try:
            codecs.getincrementaldecoder("utf-8")().decode(raw_data[:10000], final=False)
            return "utf-8"
        except UnicodeDecodeError:
            pass

        if any(0x80 <= byte <= 0x9F for byte in raw_data[:10000]):
            try:
                raw_data[:10000].decode("windows-1252")
                return "windows-1252"
            except UnicodeDecodeError:
                pass
        return "latin-1"

    def _detect_delimiter(self, file_path: Path, encoding: str, skip_rows: int = 0) -> str | None:
        """Detect CSV delimiter."""
        try:
            with open(file_path, encoding=encoding, errors="ignore") as f:
                sample = f.read(8192)
        except OSError:
            return ","

        return self._detect_delimiter_from_text(sample, skip_rows)

    def _detect_delimiter_from_bytes(
        self, raw_data: bytes, encoding: str, skip_rows: int = 0
    ) -> str | None:
        """Detect delimiter from raw bytes."""
        try:
            sample = raw_data[:8192].decode(encoding, errors="ignore")
        except (UnicodeDecodeError, LookupError):
            return ","

        return self._detect_delimiter_from_text(sample, skip_rows)

    def _detect_delimiter_from_text(self, sample: str, skip_rows: int = 0) -> str | None:
        """Detect delimiter from text sample (None indicates single-column no-split mode)."""
        lines = sample.splitlines()
        if skip_rows and skip_rows >= len(lines):
            return None
        if skip_rows:
            lines = lines[skip_rows:]
        sample = "\n".join(lines).lstrip("\ufeff")
        if not sample:
            return ","

        best_delimiter: str | None = None
        best_score = (False, 0, 0, 0)
        unquoted = mask_quoted_fields(sample)
        logical_lines = (
            [line for line in unquoted.split("\n") if line] if unquoted != sample else []
        )
        for delim in (",", "\t", ";", "|"):
            if delim not in unquoted:
                continue
            try:
                with io.StringIO(sample) as stream:
                    records = csv.reader(stream, delimiter=delim)
                    rows = list(islice((row for row in records if row), 15))
            except csv.Error:
                continue
            # A wrong dialect can split a quoted header at a comma that
            # also appears outside quotes in a later record. Such a split
            # yields more records or fields than the unquoted separators allow.
            if logical_lines and (
                len(rows) > len(logical_lines)
                or any(
                    len(row) > line.count(delim) + 1
                    for row, line in zip(rows, logical_lines, strict=False)
                )
            ):
                continue
            # With the wrong separator, quoted newlines become extra records.
            # Prefer a consistent table beginning at the header over a larger
            # count of incidental matches below it.
            consistent = (
                len(rows) >= 2
                and len(rows[0]) > 1
                and all(len(row) == len(rows[0]) for row in rows[1:])
            )
            score = (consistent, *self._dialect_score(rows))
            if score > best_score:
                best_score = score
                best_delimiter = delim
        return best_delimiter

    @staticmethod
    def _dialect_score(rows: list[list[str]]) -> tuple[int, int, int]:
        """Prefer consistent record widths and intact numeric fields."""
        for index, header in enumerate(rows[:6]):
            if len(header) < 2:
                continue
            width = len(header)
            matching = [row for row in rows[index + 1 :] if len(row) == width]
            if index:
                # A single-column file may contain decimal commas or repeated
                # punctuation. Require evidence of a header below a banner.
                labels = [v.strip() for v in header if v.strip()]
                if (
                    not matching
                    or len(labels) < 2
                    or not all(any(c.isalpha() for c in label) for label in labels)
                ):
                    continue
                if any(a == b for a, b in zip(header, matching[0], strict=True) if a):
                    continue
            numbers = sum(
                bool(re.fullmatch(r"[+-]?\d+(?:[.,]\d+)?", value.strip()))
                for row in matching
                for value in row
            )
            return len(matching) + 1, numbers, width
        return 0, 0, 0

    def get_sheet_names(self, file_source: FileSource | SourceHandle) -> list[str]:
        """Get sheet names (always returns single element for CSV)."""
        return ["Sheet1"]

    def validate(self, file_source: FileSource | SourceHandle) -> tuple[bool, str | None]:
        """Validate that file can be parsed."""
        source = SourceHandle.coerce(file_source)
        try:
            if source.is_stream:
                try:
                    with source.open_binary() as stream:
                        probe = stream.read(1024)
                    if not isinstance(probe, (bytes, bytearray, memoryview)):
                        raise TypeError(
                            "Binary source read() must return bytes, bytearray, or "
                            f"memoryview; got {type(probe).__name__}"
                        )
                    return True, None
                except Exception as e:
                    return False, str(e)

            file_path = source.path
            if file_path is None:
                return False, "Path-backed CSV source is missing its path"
            try:
                encoding = self._detect_encoding(file_path, "utf-8")
                with open(file_path, encoding=encoding, errors="ignore") as stream:
                    stream.read(1024)
                return True, None
            except Exception as e:
                return False, str(e)
        finally:
            if source is not file_source:
                source.close()
