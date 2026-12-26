"""Locale inference from independent number-format examples and worksheets."""

from __future__ import annotations

import openpyxl
import pytest

from messy_xlsx.detection import LocaleDetector

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    ("us_count", "european_count", "expected"),
    [
        (4, 0, ("en_US", ".", ",")),
        (0, 4, ("de_DE", ",", ".")),
        (3, 1, ("en_US", ".", ",")),
        (1, 3, ("de_DE", ",", ".")),
        (2, 2, ("en_US", ".", ",")),
    ],
)
def test_locale_follows_majority_independent_of_sample_order(us_count, european_count, expected):
    us = [f"{number:,.2f}" for number in (-4195.04, 2080.5, 8715.7, 7300)]
    eu = [value.translate(str.maketrans(".,", ",.")) for value in us]
    samples = ["", "Total", "700", *us[:us_count], *eu[:european_count]]
    detector = LocaleDetector()
    result = detector.detect_from_samples(samples)
    assert (result.locale, result.decimal_separator, result.thousands_separator) == expected
    assert 0 <= result.confidence <= 1
    assert result == detector.detect_from_samples(samples[::-1])


@pytest.mark.parametrize("samples", [[], ["1000", "-4", "0"], ["N/A", "no amounts"]])
def test_no_locale_evidence_uses_default_separators(samples):
    result = LocaleDetector().detect_from_samples(samples)
    assert (result.locale, result.decimal_separator, result.thousands_separator) == (
        "en_US",
        ".",
        ",",
    )


@pytest.mark.parametrize("num_fmt", ["#.##0,00", "0,00", "[$€-2]#,##0.00"])
def test_worksheet_detect_prefers_european_number_format_codes(num_fmt):
    """Explicit European number format codes take precedence over text values."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Amount"
    ws["A2"] = 1234.56
    ws["A2"].number_format = num_fmt
    ws["B2"] = "$1,234.56"  # US text distracted by explicit format code

    info = LocaleDetector().detect(
        ws, data_region={"start_row": 1, "end_row": 5, "start_col": 1, "end_col": 3}
    )
    wb.close()

    assert (info.locale, info.decimal_separator, info.thousands_separator) == ("de_DE", ",", ".")
    assert info.confidence == pytest.approx(0.9)


def test_worksheet_detect_text_fallback_data_region_and_default():
    """Worksheet detect() uses text samples when formats are General, respects data_region, and defaults to en_US."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Price"
    ws["A2"] = "1.234,56"
    ws["A3"] = "2.345,67"
    # Default data_region=None
    eu_info = LocaleDetector().detect(ws)
    assert (eu_info.locale, eu_info.decimal_separator, eu_info.thousands_separator) == (
        "de_DE",
        ",",
        ".",
    )

    # Empty data_region outside populated cells falls back to en_US
    empty_info = LocaleDetector().detect(
        ws, data_region={"start_row": 10, "end_row": 15, "start_col": 5, "end_col": 8}
    )
    assert (empty_info.locale, empty_info.decimal_separator, empty_info.thousands_separator) == (
        "en_US",
        ".",
        ",",
    )
    wb.close()


@pytest.mark.parametrize(
    ("samples", "expected_locale"),
    [
        (["0.001", "0.125", "0.00001"], "en_US"),
        (["1.2345", "3.14159"], "en_US"),
        (["192.168.1.100", "10.0.0.200"], "en_US"),
        (["1.2.300", "2.0.100"], "en_US"),
        (["1.234", "2.345"], "en_US"),
        (["1.234,567", "2.345,678"], "de_DE"),
        (["€1.234,56", "-2.345,67", "(3.456,78)"], "de_DE"),
        (["0,125", "0,001"], "de_DE"),
        (["1.234.567", "2.345.678"], "de_DE"),
    ],
)
def test_locale_detector_handles_three_plus_decimals_ips_and_currency(samples, expected_locale):
    """3+ decimals, IPs, semver, and ambiguous single-dot 3-digit values do not misclassify as de_DE."""
    info = LocaleDetector().detect_from_samples(samples)
    assert info.locale == expected_locale
