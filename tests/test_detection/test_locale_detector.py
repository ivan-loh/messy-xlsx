"""Locale inference from independent number-format examples."""

import pytest

from messy_xlsx.detection import LocaleDetector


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
