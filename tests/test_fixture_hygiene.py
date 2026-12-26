"""Guardrails ensuring committed test fixtures remain synthetic, PII-free, and structurally valid."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

pytestmark = pytest.mark.contract

TESTS_ROOT = Path(__file__).parent
XLSX_FIXTURES = sorted(TESTS_ROOT.glob("**/*.xlsx"))

ALLOWED_EMAIL_DOMAINS = frozenset(
    {"example.invalid", "example.com", "example.org", "example.net", "test", "localhost"}
)
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@([A-Za-z0-9.-]+\.[A-Za-z]{2,})")
NANP_PHONE_RE = re.compile(r"\b(\d{3})-(\d{3})-(\d{4})\b")
SSN_RE = re.compile(r"\b(?!000|666|9\d{2})\d{3}-(?!00)\d{2}-(?!0000)\d{4}\b")
SECRET_RE = re.compile(
    r"(?:BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY|ghp_[A-Za-z0-9]{20,}|AKIA[0-9A-Z]{16}|sk-[A-Za-z0-9]{20,})"
)
LOCAL_PATH_RE = re.compile(r"(?:/Users/[A-Za-z0-9._-]+/|/home/[A-Za-z0-9._-]+/|C:\\Users\\)")

# Previously scrubbed personal/corporate/ERP tokens that must never regress into tests.
FORBIDDEN_SCRUBBED_TOKENS = (
    "Ahmad Zaki bin Hassan",
    "Siti Nurhaliza binti Mohamed",
    "Tan Ah Kow",
    "Kopitiam Kita Sdn Bhd",
    "Bosch Asia Pacific",
    "Dyson Manufacturing",
    "Intel Equipment Supplier",
    "Petronas Fabrication",
    "Alcan Metals",
    "Southern Steel",
    "TP04820011024-404",
    "1800006680021002554",
    "886-11285432-OP",
    "PR24070163",
    "PR25030467",
    "Data 21.10pm",
)


def _iter_xml_text(archive: zipfile.ZipFile) -> list[tuple[str, str]]:
    chunks: list[tuple[str, str]] = []
    for info in archive.infolist():
        if info.filename.endswith((".xml", ".rels")):
            raw = archive.read(info.filename)
            chunks.append((info.filename, raw.decode("utf-8", errors="ignore")))
    return chunks


def test_committed_xlsx_fixtures_have_no_personal_metadata():
    """No committed .xlsx fixture may carry personal author/company metadata or custom properties."""
    assert XLSX_FIXTURES, "Expected committed .xlsx fixtures under tests/"
    dc_creator = "{http://purl.org/dc/elements/1.1/}creator"
    cp_last_mod = (
        "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}lastModifiedBy"
    )
    app_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}"

    for fixture in XLSX_FIXTURES:
        with zipfile.ZipFile(fixture) as archive:
            names = set(archive.namelist())
            assert "docProps/custom.xml" not in names, f"Unexpected custom.xml in {fixture}"
            assert not any(n.startswith("xl/comments") for n in names), f"Comments in {fixture}"
            assert not any(n.startswith("xl/externalLinks") for n in names), (
                f"External links in {fixture}"
            )

            if "docProps/core.xml" in names:
                core = ET.fromstring(archive.read("docProps/core.xml"))
                creator = (core.findtext(dc_creator) or "").strip()
                last_mod = (core.findtext(cp_last_mod) or "").strip()
                assert creator in {"", "openpyxl"}, f"Unexpected creator {creator!r} in {fixture}"
                assert last_mod == "", f"Unexpected lastModifiedBy {last_mod!r} in {fixture}"

            if "docProps/app.xml" in names:
                app = ET.fromstring(archive.read("docProps/app.xml"))
                for tag in ("Company", "Manager"):
                    value = (app.findtext(f"{app_ns}{tag}") or "").strip()
                    assert value == "", f"Unexpected {tag}={value!r} in {fixture}"


def test_committed_xlsx_fixtures_have_no_pii_secrets_or_scrubbed_regressions():
    """Scan every committed .xlsx XML entry for real emails, dialable phones, secrets, or scrubbed tokens."""
    for fixture in XLSX_FIXTURES:
        with zipfile.ZipFile(fixture) as archive:
            for member, text in _iter_xml_text(archive):
                for match in EMAIL_RE.finditer(text):
                    domain = match.group(1).lower()
                    assert domain in ALLOWED_EMAIL_DOMAINS, (
                        f"Non-reserved email domain {domain!r} in {fixture.name}:{member}"
                    )

                for match in NANP_PHONE_RE.finditer(text):
                    npa, exchange = match.group(1), match.group(2)
                    assert npa == "555" and exchange == "555", (
                        f"Dialable phone {match.group(0)!r} in {fixture.name}:{member}"
                    )

                assert not SSN_RE.search(text), f"SSN-like pattern in {fixture.name}:{member}"
                assert not SECRET_RE.search(text), f"Secret-like pattern in {fixture.name}:{member}"
                assert not LOCAL_PATH_RE.search(text), f"Local path in {fixture.name}:{member}"

                for token in FORBIDDEN_SCRUBBED_TOKENS:
                    assert token not in text, (
                        f"Scrubbed token {token!r} reappeared in {fixture.name}:{member}"
                    )


def test_python_tests_contain_no_secrets_local_paths_or_scrubbed_erp_tokens():
    """Guard test source files against leaked local paths, secrets, or scrubbed ERP identifiers."""
    self_path = Path(__file__).resolve()
    for py_file in sorted(TESTS_ROOT.glob("**/*.py")):
        if py_file.resolve() == self_path:
            continue
        content = py_file.read_text(encoding="utf-8")
        assert not SECRET_RE.search(content), f"Secret-like token in {py_file}"
        assert not LOCAL_PATH_RE.search(content), f"Hardcoded local path in {py_file}"
        for token in FORBIDDEN_SCRUBBED_TOKENS:
            assert token not in content, f"Scrubbed token {token!r} reappeared in {py_file}"


def test_malformed_fixtures_preserve_their_intentional_defects():
    """Ensure scrubbing never repairs the intentional defects in tests/generated_messy/malformed/."""
    malformed_dir = TESTS_ROOT / "generated_messy" / "malformed"
    for fixture in sorted(malformed_dir.glob("*.xlsx")):
        with zipfile.ZipFile(fixture) as archive:
            names = set(archive.namelist())
            if "missing_workbook_xml" in fixture.name:
                assert "xl/workbook.xml" not in names
            elif "broken_sheet_xml" in fixture.name:
                assert b"<broken>" in archive.read("xl/worksheets/sheet1.xml")
            elif "broken_content_types" in fixture.name:
                assert b"<broken>" in archive.read("[Content_Types].xml")
