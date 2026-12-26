"""Guardrails ensuring committed test fixtures remain synthetic, PII-free, and structurally valid."""

from __future__ import annotations

import hashlib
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

# Truncated SHA-256 digests (casefolded UTF-8) of previously scrubbed personal,
# corporate, and ERP tokens so regressions are blocked without storing raw tokens.
_FORBIDDEN_TOKEN_HASHES = frozenset(
    {
        "dd891379de962f4d",
        "fc052294535923cc",
        "e670bc7764a951ce",
        "8de983a9d5e24da9",
        "c464050043bcb022",
        "4d3b80c03ab02e5e",
        "bd3faa0317971fda",
        "88da73b96302299b",
        "92830f1c1e21fff0",
        "0ae7701c29861070",
        "1d189f43d0e96df0",
        "7470a8a58bc7c1c5",
        "80c92a7fc87aa2ff",
        "18f61d8a40892fb1",
        "6e8e5682b64bd835",
        "633ba7cfc698b092",
    }
)
_QUOTED_LITERAL_RE = re.compile(r"""(['"])([^'"\n]{4,80})\1""")
_XML_TEXT_RE = re.compile(r">([^<]{4,120})<")


def _token_digest(text: str) -> str:
    return hashlib.sha256(text.strip().casefold().encode("utf-8")).hexdigest()[:16]


def _has_forbidden_token(text: str) -> bool:
    """Check candidate spans and 1..4-word n-grams against hashed scrubbed tokens."""
    if _token_digest(text) in _FORBIDDEN_TOKEN_HASHES:
        return True
    words = text.split()
    n = len(words)
    for size in (1, 2, 3, 4):
        for i in range(n - size + 1):
            candidate = " ".join(words[i : i + size])
            if _token_digest(candidate) in _FORBIDDEN_TOKEN_HASHES:
                return True
    return False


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

                for match in _XML_TEXT_RE.finditer(text):
                    assert not _has_forbidden_token(match.group(1)), (
                        f"Previously scrubbed token reappeared in {fixture.name}:{member}"
                    )


def test_python_tests_contain_no_secrets_local_paths_or_scrubbed_erp_tokens():
    """Guard test source files against leaked local paths, secrets, or scrubbed ERP identifiers."""
    for py_file in sorted(TESTS_ROOT.glob("**/*.py")):
        content = py_file.read_text(encoding="utf-8")
        assert not SECRET_RE.search(content), f"Secret-like token in {py_file}"
        assert not LOCAL_PATH_RE.search(content), f"Hardcoded local path in {py_file}"
        for match in _QUOTED_LITERAL_RE.finditer(content):
            assert not _has_forbidden_token(match.group(2)), (
                f"Previously scrubbed token reappeared in {py_file}"
            )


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
