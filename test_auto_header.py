#!/usr/bin/env python3
"""Run the header contract tests directly, preserving the original CLI entry point."""

from pathlib import Path

if __name__ == "__main__":
    import sys

    import pytest

    root = Path(__file__).resolve().parent
    sys.path.insert(0, str(root / "src"))
    tests = root / "tests" / "test_configurations"
    raise SystemExit(
        pytest.main(
            [str(tests / "test_auto_header.py"), str(tests / "test_header_modes.py"), *sys.argv[1:]]
        )
    )
