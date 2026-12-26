"""Formula engine policy, cache isolation, circular strategies, and real formulas integration."""

from __future__ import annotations

import datetime
import sys
from io import BytesIO
from unittest.mock import Mock

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from messy_xlsx import MessyWorkbook
from messy_xlsx.exceptions import (
    CircularReferenceError,
    FormulaError,
    UnsupportedFunctionError,
)
from messy_xlsx.formulas import (
    CircularRefStrategy,
    FormulaConfig,
    FormulaEngine,
    FormulaEvaluationMode,
)

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    ("kwargs", "match"),
    [
        ({"max_iterations": 0}, "max_iterations"),
        ({"max_depth": 0}, "max_depth"),
    ],
)
def test_formula_config_rejects_non_positive_limits(kwargs, match):
    with pytest.raises(ValueError, match=match):
        FormulaConfig(**kwargs)


@pytest.mark.parametrize(
    ("mode", "cached", "expected", "evaluates"),
    [
        (FormulaEvaluationMode.DISABLED, 12, 12, False),
        (FormulaEvaluationMode.CACHED_ONLY, None, None, False),
        (FormulaEvaluationMode.CACHED_ONLY, 12, 12, False),
        (FormulaEvaluationMode.CACHED_WITH_FALLBACK, 0, 0, False),
        (FormulaEvaluationMode.CACHED_WITH_FALLBACK, False, False, False),
        (FormulaEvaluationMode.CACHED_WITH_FALLBACK, "", "", False),
        (FormulaEvaluationMode.CACHED_WITH_FALLBACK, None, 24, True),
        (FormulaEvaluationMode.ALWAYS_EVALUATE, 12, 24, True),
    ],
)
def test_engine_mode_precedence(monkeypatch, mode, cached, expected, evaluates):
    engine = FormulaEngine(FormulaConfig(mode=mode))
    calls: list[str] = []
    monkeypatch.setattr(engine, "_evaluate_formula", lambda ref: calls.append(ref) or 24)
    result = engine.evaluate("Data", 7, 28, cached_value=cached)
    assert result == expected
    assert type(result) is type(expected)
    assert calls == (["Data!AB7"] if evaluates else [])


def test_cache_scoping_and_same_file_reload_short_circuit(tmp_path, monkeypatch):
    one = tmp_path / "one.xlsx"
    two = tmp_path / "two.xlsx"
    for path in (one, two):
        wb = openpyxl.Workbook()
        wb.active["A2"] = 1
        wb.save(path)
        wb.close()

    engine = FormulaEngine()
    results = iter([10, 11, 12, 13, 14])
    calls: list[str] = []
    monkeypatch.setattr(engine, "_evaluate_formula", lambda ref: calls.append(ref) or next(results))

    load_count = 0
    orig_load = engine._load_model

    def counting_load(source):
        nonlocal load_count
        load_count += 1
        return orig_load(source)

    monkeypatch.setattr(engine, "_load_model", counting_load)

    engine.load_workbook(one)
    assert engine.evaluate("Data", 2, 1) == 10
    assert engine.evaluate("Data", 2, 1) == 10
    # Loading the same path is a no-op and preserves the cache.
    engine.load_workbook(one)
    assert engine.evaluate("Data", 2, 1) == 10
    assert load_count == (1 if engine.formulas_available else 0)

    assert engine.evaluate("Data", 3, 1) == 11
    assert engine.evaluate("Other", 2, 1) == 12
    engine.clear_cache()
    assert engine.evaluate("Data", 2, 1) == 13
    engine.load_workbook(two)
    assert engine.evaluate("Data", 2, 1) == 14
    assert calls == ["Data!A2", "Data!A3", "Other!A2", "Data!A2", "Data!A2"]


def test_load_workbook_degrades_gracefully_on_corrupt_file(tmp_path):
    bad = tmp_path / "corrupt.xlsx"
    bad.write_bytes(b"not a zip archive at all")
    engine = FormulaEngine(FormulaConfig(unsupported_value="N/A"))
    engine.load_workbook(bad)
    assert engine._formulas_model is None
    assert engine.evaluate("Sheet", 1, 1) == "N/A"


def test_absent_formulas_reports_unavailable_and_honors_unsupported_policy(monkeypatch):
    monkeypatch.setitem(sys.modules, "formulas", None)
    engine = FormulaEngine(FormulaConfig(unsupported_value="#MISSING"))
    assert engine.is_available is False
    assert engine.formulas_available is False
    assert not hasattr(engine, "xlcalc_available")
    engine.load_workbook("any.xlsx")
    assert engine.evaluate("Sheet", 1, 1) == "#MISSING"

    strict = FormulaEngine(FormulaConfig(raise_on_unsupported=True))
    with pytest.raises(UnsupportedFunctionError) as caught:
        strict.evaluate("Data", 7, 2)
    assert caught.value.context["cell_ref"] == "Data!B7"


def test_max_depth_guard_raises_formula_error():
    engine = FormulaEngine(FormulaConfig(max_depth=2))
    engine._eval_stack = ["Sheet!A1", "Sheet!A2", "Sheet!A3"]
    with pytest.raises(FormulaError, match="Evaluation depth exceeded"):
        engine.evaluate("Sheet", 4, 1)


@pytest.mark.parametrize(
    ("strategy", "cached", "pre_cached", "expected"),
    [
        (CircularRefStrategy.ERROR, 5, None, CircularReferenceError),
        (CircularRefStrategy.RETURN_CACHED, 42, None, 42),
        (CircularRefStrategy.RETURN_CACHED, None, None, CircularReferenceError),
        (CircularRefStrategy.ITERATE, None, 99, 99),
        (CircularRefStrategy.ITERATE, 7, None, 7),
        (CircularRefStrategy.ITERATE, None, None, 0),
    ],
)
def test_circular_reference_strategies(strategy, cached, pre_cached, expected):
    engine = FormulaEngine(
        FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE, circular_strategy=strategy)
    )
    engine._eval_stack = ["Sheet!A1", "Sheet!B1"]
    if pre_cached is not None:
        engine._cache["Sheet!A1"] = pre_cached
        assert engine._handle_circular_ref(["Sheet!A1", "Sheet!B1", "Sheet!A1"], cached) == expected
        return
    if expected is CircularReferenceError:
        with pytest.raises(CircularReferenceError) as caught:
            engine.evaluate("Sheet", 1, 1, cached_value=cached)
        assert caught.value.context["cycle"] == ["Sheet!A1", "Sheet!B1", "Sheet!A1"]
    else:
        assert engine.evaluate("Sheet", 1, 1, cached_value=cached) == expected


def test_register_function_handles_backend_errors(monkeypatch):
    fake_formulas = Mock()
    fake_formulas.get_functions.side_effect = RuntimeError("formulas fail")
    monkeypatch.setitem(sys.modules, "formulas", fake_formulas)

    def custom_fn(x):
        return x * 2

    engine = FormulaEngine()
    engine.register_function("other_fn", custom_fn)
    assert engine._custom_functions["OTHER_FN"] is custom_fn


def test_falsy_cached_values_avoid_fallback_in_workbook(tmp_path, set_formula_cache, monkeypatch):
    """Falsy cached results (0, False, '') are returned without invoking fallback evaluation."""
    path = tmp_path / "falsy_cache.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "=1-1"
    wb.save(path)
    wb.close()
    set_formula_cache(path, "A1", "1-1", 0)

    config = FormulaConfig(mode=FormulaEvaluationMode.CACHED_WITH_FALLBACK)
    with MessyWorkbook(path, formula_config=config) as workbook:
        called: list[str] = []
        monkeypatch.setattr(
            workbook._formula_engine,
            "_evaluate_formula",
            lambda ref: called.append(ref) or 999,
        )
        cell = workbook.get_cell("Sheet", 1, 1)
        assert cell.value == 0 and type(cell.value) is int
        assert called == []


# ============================================================================
# Real unmocked formulas>=1.3.4 integration contracts
# ============================================================================


def test_real_formulas_arithmetic_sum_cross_sheet_errors_and_dates(tmp_path):
    pytest.importorskip("formulas")
    path = tmp_path / "live_formulas.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Main"
    ws["A1"] = 10
    ws["A2"] = 20
    ws["A3"] = 30
    ws["B1"] = "=A1+A2"
    ws["B2"] = "=SUM(A1:A3)"
    ws["B3"] = "=1/0"
    ws["B4"] = "=Z99+1"
    ws["B5"] = datetime.datetime(2025, 2, 14)
    ws["B6"] = "=B5+1"
    ws["B7"] = "=A1>5"
    other = wb.create_sheet("Summary")
    other["A1"] = "=Main!B2*2"
    wb.save(path)
    wb.close()

    cfg = FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE)
    with MessyWorkbook(path, formula_config=cfg) as book:
        assert book.get_cell("Main", 1, 2).value == pytest.approx(30.0)
        assert book.get_cell("Main", 2, 2).value == pytest.approx(60.0)
        div0 = book.get_cell("Main", 3, 2)
        assert div0.value == "#DIV/0!"
        assert type(div0.value) is str
        assert div0.is_error is True
        assert book.get_cell("Main", 4, 2).value == pytest.approx(1.0)
        assert book.get_cell("Main", 6, 2).value == pytest.approx(45703.0)
        bool_cell = book.get_cell("Main", 7, 2)
        assert bool_cell.value is True and type(bool_cell.value) is bool
        assert book.get_cell("Summary", 1, 1).value == pytest.approx(120.0)
        assert book._formula_engine._formulas_model is not None

    # close() clears formula model/solution caches
    assert "_formula_engine" not in book.__dict__


def test_real_formulas_bytesio_stream_and_cursor_preservation():
    pytest.importorskip("formulas")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "StreamSheet"
    ws["A1"] = 7
    ws["B1"] = 6
    ws["C1"] = "=A1*B1"
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(5)

    cfg = FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE)
    with MessyWorkbook(buf, formula_config=cfg) as book:
        cell = book.get_cell("StreamSheet", 1, 3)
        assert cell.value == pytest.approx(42.0)
        assert cell.formula == "=A1*B1"
    assert not buf.closed and buf.tell() == 5


def test_real_formulas_array_formula_and_datatable_isolation():
    pytest.importorskip("formulas")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 3
    ws["A2"] = 5
    ws["B1"] = "=A1+A2"
    ws["D1"] = ArrayFormula("D1:D2", "=A1:A2*2")
    ws["E1"] = DataTableFormula(ref="E1:E2", r1="A1")
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)

    # DISABLED mode must expose formula text, never raw ArrayFormula/DataTableFormula objects
    with MessyWorkbook(buf, formula_config=FormulaConfig(mode=FormulaEvaluationMode.DISABLED)) as b:
        d1 = b.get_cell("Sheet", 1, 4)
        d2 = b.get_cell("Sheet", 2, 4)
        e1 = b.get_cell("Sheet", 1, 5)
        assert d1.formula == "=A1:A2*2" and d1.value == "=A1:A2*2"
        assert d2.formula == "=A1:A2*2" and d2.value == "=A1:A2*2"
        assert not isinstance(e1.value, DataTableFormula)

    # ALWAYS_EVALUATE evaluates both anchor and follower of ArrayFormula and ignores DataTableFormula
    with MessyWorkbook(
        buf, formula_config=FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE)
    ) as book:
        assert book.get_cell("Sheet", 1, 2).value == pytest.approx(8.0)
        assert book.get_cell("Sheet", 1, 4).value == pytest.approx(6.0)
        assert book.get_cell("Sheet", 2, 4).value == pytest.approx(10.0)


def test_real_formulas_blocks_external_links_and_missing_sheets(tmp_path, capsys):
    pytest.importorskip("formulas")
    secret = tmp_path / "secret.xlsx"
    swb = openpyxl.Workbook()
    swb.active["A1"] = "TOP_SECRET_VALUE"
    swb.save(secret)
    swb.close()

    attacker = tmp_path / "attacker.xlsx"
    awb = openpyxl.Workbook()
    ws = awb.active
    ws["A1"] = "='[secret.xlsx]Sheet'!A1"
    ws["A2"] = "=[1]Sheet!A1"
    ws["A3"] = "=SUM('[secret.xlsx]Sheet'!A1:B2)"
    ws["A4"] = "=INDIRECT(\"'[secret.xlsx]Sheet'!A1\")"
    ws["A5"] = "=MissingSheet!A1"
    awb.save(attacker)
    awb.close()

    cfg = FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE)
    with MessyWorkbook(attacker, formula_config=cfg) as book:
        for row in range(1, 6):
            cell = book.get_cell("Sheet", row, 1)
            assert cell.value == "#REF!", f"row {row} returned {cell.value!r}"
            assert cell.is_error is True

    captured = capsys.readouterr()
    assert "TOP_SECRET" not in captured.out and "TOP_SECRET" not in captured.err


def test_real_formulas_register_custom_function(tmp_path):
    formulas = pytest.importorskip("formulas")
    path = tmp_path / "custom_fn.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 11
    ws["B1"] = "=MY_TRIPLE_TEST_FN(A1)"
    wb.save(path)
    wb.close()

    funcs = formulas.get_functions()
    try:
        engine = FormulaEngine(FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE))
        engine.register_function("my_triple_test_fn", lambda x: x * 3)
        engine.load_workbook(path)
        assert engine.evaluate("Sheet", 1, 2) == pytest.approx(33.0)
    finally:
        funcs.pop("MY_TRIPLE_TEST_FN", None)


@pytest.mark.parametrize(
    ("strategy", "cached", "expected"),
    [
        (CircularRefStrategy.ERROR, 5, CircularReferenceError),
        (CircularRefStrategy.RETURN_CACHED, 42, 42),
        (CircularRefStrategy.RETURN_CACHED, None, CircularReferenceError),
        (CircularRefStrategy.ITERATE, 7, 7),
        (CircularRefStrategy.ITERATE, None, 0),
    ],
)
def test_real_formulas_circular_reference_workbook(tmp_path, strategy, cached, expected):
    pytest.importorskip("formulas")
    path = tmp_path / "circular.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "=B1+1"
    ws["B1"] = "=A1+1"
    wb.save(path)
    wb.close()

    engine = FormulaEngine(
        FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE, circular_strategy=strategy)
    )
    engine.load_workbook(path)
    if expected is CircularReferenceError:
        with pytest.raises(CircularReferenceError) as caught:
            engine.evaluate("Sheet", 1, 1, cached_value=cached)
        assert caught.value.context["cycle"]
    else:
        assert engine.evaluate("Sheet", 1, 1, cached_value=cached) == expected
