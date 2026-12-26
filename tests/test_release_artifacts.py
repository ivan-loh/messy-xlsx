"""Check the exact shipping file set and reject non-source payloads without extraction."""

import sys
import tarfile
import tomllib
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]


def _expected_files(wheel):
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    package = project["name"].replace("-", "_")
    release = f"{package}-{project['version']}"
    source = ROOT / "src"
    files = {
        p.relative_to(source).as_posix(): p.read_bytes()
        for p in (source / package).rglob("*")
        if p.is_file() and (p.suffix == ".py" or p.name == "py.typed")
    }
    if wheel:
        metadata = f"{release}.dist-info/"
        for name in ("METADATA", "WHEEL", "RECORD"):
            files[metadata + name] = None
        files[metadata + "licenses/LICENSE"] = (ROOT / "LICENSE").read_bytes()
        return files

    files = {f"{release}/src/{name}": data for name, data in files.items()}
    for name in ("LICENSE", "README.md", "CHANGELOG.md", "pyproject.toml", "hatch_build.py"):
        files[f"{release}/{name}"] = (ROOT / name).read_bytes()
    files[f"{release}/PKG-INFO"] = None
    return files


def _members(artifact):
    if artifact.suffix == ".whl":
        with ZipFile(artifact) as archive:
            for entry in archive.infolist():
                yield entry.filename, archive.read(entry)
    else:
        with tarfile.open(artifact, "r:gz") as archive:
            for member in archive:
                if not member.isfile():
                    raise ValueError("Unexpected non-file package entry")
                with archive.extractfile(member) as stream:
                    yield member.name, stream.read()


def verify_artifact(artifact):
    expected = _expected_files(artifact.suffix == ".whl")
    for name, data in _members(artifact):
        # Diagnostics deliberately omit any unexpected path or content.
        if name not in expected:
            raise ValueError("Unexpected or duplicate package entry")
        original = expected.pop(name)
        if original is not None and data != original:
            raise ValueError("Shipped source differs from the checkout")
        if "\0" in data.decode("utf-8"):
            raise ValueError("Binary data in text package entry")
    if expected:
        raise ValueError("Incomplete package")


def main(directory):
    artifacts = list(directory.iterdir())
    if (
        len(artifacts) != 2
        or not any(p.suffix == ".whl" for p in artifacts)
        or not any(p.name.endswith(".tar.gz") for p in artifacts)
    ):
        raise ValueError("Expected exactly one wheel and one source distribution")
    for artifact in artifacts:
        verify_artifact(artifact)


def test_ignore_rules_do_not_name_individual_spreadsheets():
    import pytest

    extensions = (".xls", ".xlsx", ".xlsb", ".xlsm", ".ods", ".csv", ".tsv")
    for line in (ROOT / ".gitignore").read_text(encoding="utf-8").splitlines():
        name = Path(line.strip()).name.lower()
        if name.endswith(extensions) and "*" not in name:
            pytest.fail("Use a generic ignore pattern instead of a spreadsheet filename")


def test_unexpected_workbook_is_rejected_without_printing_its_name(tmp_path):
    import pytest

    wheel = tmp_path / "generated.whl"
    with ZipFile(wheel, "w") as archive:
        archive.writestr("unexpected.xlsx", b"synthetic")
    with pytest.raises(ValueError, match="Unexpected") as error:
        verify_artifact(wheel)
    assert "unexpected.xlsx" not in str(error.value)


def test_source_archive_rejects_ignore_files_without_echoing_their_content(tmp_path):
    import pytest

    root = next(iter(_expected_files(False))).split("/")[0]
    for name in (".gitignore", ".hgignore"):
        data = b"private-example.xlsx"
        path = tmp_path / "source.tar.gz"
        with tarfile.open(path, "w:gz") as archive:
            entry = tarfile.TarInfo(f"{root}/{name}")
            entry.size = len(data)
            archive.addfile(entry, BytesIO(data))
        with pytest.raises(ValueError, match="Unexpected") as error:
            verify_artifact(path)
        assert data.decode() not in str(error.value)


def test_disguised_payload_and_missing_files_are_rejected(tmp_path):
    import pytest

    for data, error in [(b"changed", "differs"), ((ROOT / "LICENSE").read_bytes(), "Incomplete")]:
        archive_path = tmp_path / "source.tar.gz"
        name = next(name for name in _expected_files(False) if name.endswith("/LICENSE"))

        with tarfile.open(archive_path, "w:gz") as archive:
            entry = tarfile.TarInfo(name)
            entry.size = len(data)
            archive.addfile(entry, BytesIO(data))
        with pytest.raises(ValueError, match=error):
            verify_artifact(archive_path)


def test_version_matches_pyproject():
    """Ensure __version__ in __init__.py matches pyproject.toml."""
    import messy_xlsx

    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    assert messy_xlsx.__version__ == project["version"]


def test_py_typed_exists():
    """Ensure py.typed marker exists for PEP 561 compliance."""
    import messy_xlsx

    py_typed = Path(messy_xlsx.__file__).parent / "py.typed"
    assert py_typed.exists(), f"py.typed marker not found at {py_typed}"


if __name__ == "__main__":
    main(Path(sys.argv[1]))
