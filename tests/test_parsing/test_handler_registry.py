"""Unit and contract tests for HandlerRegistry and FormatHandler base utilities."""

from __future__ import annotations

import pandas as pd
import pytest

from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.parsing import CSVHandler, HandlerRegistry, XLSHandler, XLSXHandler
from messy_xlsx.parsing.base_handler import FormatHandler, ParseOptions
from messy_xlsx.parsing.handler_registry import get_registry

pytestmark = pytest.mark.contract


class _DummyHandler(FormatHandler):
    """Minimal FormatHandler subclass without _accepts_source_handle (legacy protocol)."""

    def __init__(self, fmt: str = "xlsx", *, fail_exc: Exception | None = None):
        self.fmt = fmt
        self.fail_exc = fail_exc
        self.called = False

    def can_handle(self, format_type: str) -> bool:
        return format_type == self.fmt

    def parse(self, file_source, sheet, options):
        self.called = True
        if self.fail_exc is not None:
            raise self.fail_exc
        return pd.DataFrame({"recovered": [True]})

    def get_sheet_names(self, file_source):
        self.called = True
        if self.fail_exc is not None:
            raise self.fail_exc
        return ["RecoveredSheet"]

    def validate(self, file_source):
        self.called = True
        if self.fail_exc is not None:
            return False, str(self.fail_exc)
        return True, None


class TestHandlerRegistry:
    """Test handler lookup, registration priority, fallback chains, and validation contracts."""

    @pytest.mark.parametrize(
        ("fmt", "expected_cls"),
        [
            ("xlsx", XLSXHandler),
            ("xlsm", XLSXHandler),
            ("xls", XLSHandler),
            ("csv", CSVHandler),
            ("tsv", CSVHandler),
            ("txt", CSVHandler),
            ("unsupported", type(None)),
        ],
    )
    def test_get_handler_for_supported_and_unsupported_formats(self, fmt, expected_cls):
        registry = HandlerRegistry()
        handler = registry.get_handler(fmt)
        assert isinstance(handler, expected_cls)

    def test_register_handler_priority_and_global_singleton(self):
        registry = HandlerRegistry(handlers=[])
        first = _DummyHandler("csv")
        second = _DummyHandler("csv")
        registry.register_handler(first)  # default priority=-1 appends
        registry.register_handler(second, priority=0)  # prepends
        assert registry.handlers == [second, first]
        assert isinstance(get_registry(), HandlerRegistry)

    def test_parse_with_fallback(self, sample_xlsx):
        """A real fallback must honor the requested sheet and row limit."""
        calls = []

        class FailingPrimary(XLSXHandler):
            def parse(self, file_source, sheet, options):
                calls.append(sheet)
                raise ValueError("primary failed")

        registry = HandlerRegistry()
        registry.register_handler(FailingPrimary(), priority=0)
        result = registry.parse(
            file_source=sample_xlsx, sheet="Data", options=ParseOptions(max_rows=2)
        )
        assert calls == ["Data"]
        assert result.to_dict("list") == {
            "Name": ["Alice", "Bob"],
            "Age": [30, 25],
            "City": ["New York", "Los Angeles"],
        }

    def test_fallback_only_uses_compatible_handlers_and_records_attempts(self, sample_xlsx):
        """Incompatible handlers are skipped; failing compatible handlers record attempted_formats."""
        primary = _DummyHandler("xlsx", fail_exc=ValueError("primary failed"))
        incompatible = _DummyHandler("unrelated")
        backup = _DummyHandler("xlsx", fail_exc=RuntimeError("backup failed"))
        registry = HandlerRegistry(handlers=[primary, incompatible, backup])

        with pytest.raises(FormatError, match="All handlers failed") as caught:
            registry.parse(sample_xlsx, "Data", ParseOptions(), format_type="xlsx")

        assert incompatible.called is False
        assert caught.value.context["attempted_formats"] == ["_DummyHandler", "_DummyHandler"]

    def test_fallback_propagates_fatal_error_from_backup_handler(self, sample_xlsx):
        """Fatal OS/memory errors raised by a backup handler propagate immediately."""
        primary = _DummyHandler("xlsx", fail_exc=ValueError("primary failed"))
        fatal_backup = _DummyHandler("xlsx", fail_exc=PermissionError("denied"))
        registry = HandlerRegistry(handlers=[primary, fatal_backup])

        with pytest.raises(PermissionError, match="denied"):
            registry.parse(sample_xlsx, "Data", ParseOptions(), format_type="xlsx")

        with pytest.raises(PermissionError, match="denied"):
            registry.get_sheet_names(sample_xlsx, format_type="xlsx")

    def test_fallback_preserves_compatible_custom_handlers_for_parse_and_sheets(self, sample_xlsx):
        """Compatible backups recover both parse() and get_sheet_names(), and all-fail falls back to ['Sheet1']."""
        primary = _DummyHandler("xlsx", fail_exc=ValueError("primary failed"))
        incompatible = _DummyHandler("unrelated")
        backup = _DummyHandler("xlsx")
        registry = HandlerRegistry(handlers=[primary, incompatible, backup])

        assert registry.parse(sample_xlsx, "Data", ParseOptions(), format_type="xlsx").to_dict(
            "list"
        ) == {"recovered": [True]}
        assert registry.get_sheet_names(sample_xlsx, format_type="xlsx") == ["RecoveredSheet"]
        assert incompatible.called is False

        # All handlers failing in get_sheet_names falls back to ["Sheet1"]
        all_fail = HandlerRegistry(
            handlers=[
                _DummyHandler("xlsx", fail_exc=ValueError("a")),
                _DummyHandler("xlsx", fail_exc=ValueError("b")),
            ]
        )
        assert all_fail.get_sheet_names(sample_xlsx, format_type="xlsx") == ["Sheet1"]

    def test_validate_handles_missing_file_unknown_no_handler_and_legacy_handler(self, tmp_path):
        registry = HandlerRegistry()

        ok_missing, err_missing = registry.validate(tmp_path / "absent.xlsx")
        assert not ok_missing and "File not found" in (err_missing or "")

        ok_none, err_none = registry.validate(tmp_path / "absent.xlsx", format_type="xlsb")
        assert (ok_none, err_none) == (False, "No handler for format: xlsb")

        sample = tmp_path / "x.xlsx"
        sample.write_bytes(b"placeholder")
        legacy = _DummyHandler("xlsx")
        custom_registry = HandlerRegistry(handlers=[legacy])
        assert custom_registry.validate(sample, format_type="xlsx") == (True, None)
        assert legacy.called is True


def test_format_handler_base_row_limits_and_column_name_generation():
    """Cover FormatHandler._apply_row_limits and _generate_column_names edge branches."""
    handler = _DummyHandler("csv")
    df = pd.DataFrame({"a": [0, 1, 2, 3, 4, 5]})

    # All limits active
    limited = handler._apply_row_limits(df, ParseOptions(skip_rows=1, skip_footer=1, max_rows=2))
    assert limited["a"].tolist() == [1, 2]
    # No limits active
    unchanged = handler._apply_row_limits(
        df, ParseOptions(skip_rows=0, skip_footer=0, max_rows=None)
    )
    assert unchanged["a"].tolist() == [0, 1, 2, 3, 4, 5]

    # _generate_column_names: header_rows=0, 1 (with None/NaN), and 2 (with empty/nan column)
    raw0 = pd.DataFrame([[1, 2], [3, 4]])
    data0, cols0 = handler._generate_column_names(raw0, header_rows=0)
    assert cols0 == ["col_0", "col_1"] and len(data0) == 2

    raw1 = pd.DataFrame([["Name", None, float("nan")], ["A", 1, 2]])
    data1, cols1 = handler._generate_column_names(raw1, header_rows=1)
    assert cols1 == ["Name", "col_1", "col_2"] and len(data1) == 1

    raw2 = pd.DataFrame(
        [
            ["Group", None, "nan"],
            ["Sub", None, "   "],
            [10, 20, 30],
        ]
    )
    data2, cols2 = handler._generate_column_names(raw2, header_rows=2)
    assert cols2 == ["Group__Sub", "col_1", "col_2"] and len(data2) == 1
    assert not isinstance(handler, FileError)
