"""Locale detection for number format parsing."""

# ============================================================================
# Imports
# ============================================================================

import logging
import re
from dataclasses import dataclass

import openpyxl

logger = logging.getLogger(__name__)

# ============================================================================
# Configuration
# ============================================================================

EUROPEAN_FORMAT_PATTERNS = [
    r"#\.##0,",
    r"0,00",
    r"\[\$€",
]

_CURRENCY_EDGE_LEAD = re.compile(r"^([+-]?)\s*(?:\$|€|£|¥|₹|CHF|kr|zł)\s*")
_CURRENCY_EDGE_TRAIL = re.compile(r"\s*(?:\$|€|£|¥|₹|CHF|kr|zł)$")
_SPACE_CHARS = re.compile(r"[\s\u00a0\u202f\u2007]+")
_NUMERIC_CHARS = re.compile(r"^[+-]?[\d.,]+$")
COMMA_DECIMAL_PATTERN = re.compile(
    r"^[+-]?(?:[1-9]\d{0,2}(?:\.\d{3})+,\d+|0,\d+|[1-9]\d{3,},\d+|[1-9]\d{0,2},(?:\d{1,2}|\d{4,}))$"
)
DOT_DECIMAL_PATTERN = re.compile(
    r"^[+-]?(?:[1-9]\d{0,2}(?:,\d{3})+\.\d+|0\.\d+|[1-9]\d{3,}\.\d+|[1-9]\d{0,2}\.(?:\d{1,2}|\d{4,}))$"
)
DOT_THOUSANDS_PATTERN = re.compile(r"^[+-]?[1-9]\d{0,2}(?:\.\d{3})+(?:,\d+|\.\d{3})$")
COMMA_THOUSANDS_PATTERN = re.compile(r"^[+-]?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+|,\d{3})$")


def _clean_token(value: str) -> str | None:
    """Strip outer accounting parens, boundary currency symbols, and Unicode spaces."""
    s = value.strip()
    if not s:
        return None
    s = _CURRENCY_EDGE_LEAD.sub(r"\1", s)
    s = _CURRENCY_EDGE_TRAIL.sub("", s).strip()
    if len(s) >= 2 and s[0] == "(" and s[-1] == ")":
        s = s[1:-1].strip()
        s = _CURRENCY_EDGE_LEAD.sub(r"\1", s)
        s = _CURRENCY_EDGE_TRAIL.sub("", s).strip()
    s = _SPACE_CHARS.sub("", s)
    if not s or not _NUMERIC_CHARS.match(s):
        return None
    return s


# ============================================================================
# Models
# ============================================================================


@dataclass
class LocaleInfo:
    """Detected locale information."""

    locale: str
    decimal_separator: str
    thousands_separator: str
    confidence: float


# ============================================================================
# Locale Detector
# ============================================================================


class LocaleDetector:
    """Detect number format locale from cell values and formats."""

    def detect(
        self, ws: openpyxl.worksheet.worksheet.Worksheet, data_region: dict | None = None
    ) -> LocaleInfo:
        """Detect locale from worksheet."""
        format_codes = []
        text_values = []

        if data_region:
            start_row = data_region.get("start_row", 1)
            end_row = min(data_region.get("end_row", 50), start_row + 50)
            start_col = data_region.get("start_col", 1)
            end_col = min(data_region.get("end_col", 20), start_col + 20)
        else:
            start_row, end_row = 1, 50
            start_col, end_col = 1, 20

        for row in range(start_row, end_row + 1):
            for col in range(start_col, end_col + 1):
                try:
                    cell = ws.cell(row, col)

                    if cell.number_format and cell.number_format != "General":
                        format_codes.append(cell.number_format)

                    if isinstance(cell.value, str):
                        text_values.append(cell.value)

                except (AttributeError, IndexError, TypeError) as e:
                    logger.debug("Locale detection skipped cell (%d, %d): %s", row, col, e)
                    continue

        european_from_formats = self._check_format_codes(format_codes)

        if european_from_formats:
            return LocaleInfo(
                locale="de_DE",
                decimal_separator=",",
                thousands_separator=".",
                confidence=0.9,
            )

        european_from_values, value_confidence = self._check_text_values(text_values)

        if european_from_values:
            return LocaleInfo(
                locale="de_DE",
                decimal_separator=",",
                thousands_separator=".",
                confidence=value_confidence,
            )

        return LocaleInfo(
            locale="en_US",
            decimal_separator=".",
            thousands_separator=",",
            confidence=0.7,
        )

    def _check_format_codes(self, format_codes: list[str]) -> bool:
        """Check if format codes indicate European locale."""
        for code in format_codes:
            for pattern in EUROPEAN_FORMAT_PATTERNS:
                if re.search(pattern, code):
                    return True
        return False

    def _check_text_values(self, text_values: list[str]) -> tuple[bool, float]:
        """Check text values for locale patterns."""
        comma_decimal_count = 0
        dot_decimal_count = 0
        dot_thousands_count = 0
        comma_thousands_count = 0

        for raw in text_values:
            value = _clean_token(raw)
            if value is None:
                continue
            if COMMA_DECIMAL_PATTERN.match(value):
                comma_decimal_count += 1
            if DOT_DECIMAL_PATTERN.match(value):
                dot_decimal_count += 1
            if DOT_THOUSANDS_PATTERN.match(value):
                dot_thousands_count += 1
            if COMMA_THOUSANDS_PATTERN.match(value):
                comma_thousands_count += 1

        european_score = comma_decimal_count + dot_thousands_count
        us_score = dot_decimal_count + comma_thousands_count

        total = european_score + us_score
        if total == 0:
            return False, 0.5

        if european_score > us_score:
            confidence = min(0.9, 0.5 + (european_score - us_score) / total)
            return True, confidence

        return False, 0.5

    def detect_from_samples(self, samples: list[str]) -> LocaleInfo:
        """Detect locale from text samples only."""
        is_european, confidence = self._check_text_values(samples)

        if is_european:
            return LocaleInfo(
                locale="de_DE",
                decimal_separator=",",
                thousands_separator=".",
                confidence=confidence,
            )

        return LocaleInfo(
            locale="en_US",
            decimal_separator=".",
            thousands_separator=",",
            confidence=0.7,
        )
