"""Formula policies for individual cells and bulk reads."""

import sys

import openpyxl
import pytest

from messy_xlsx import MessyWorkbook, SheetConfig
from messy_xlsx.exceptions import CircularReferenceError, UnsupportedFunctionError
from messy_xlsx.formulas import (
    CircularRefStrategy,
    FormulaConfig,
    FormulaEngine,
    FormulaEvaluationMode,
)

pytestmark = pytest.mark.contract


@pytest.fixture
def formula_path(tmp_path, set_formula_cache):
    path = tmp_path / "formulas.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["A", "B", "Sum"])
    wb.active.append([10, 20, "=A2+B2"])
    wb.active.append([30, 40, "=A3+B3"])
    wb.save(path)
    wb.close()
    # A stale cache distinguishes a cached read from a fresh evaluation.
    set_formula_cache(path, "C2", "A2+B2", 29)
    return path


@pytest.mark.parametrize(
    ("mode", "expected", "references"),
    [
        (FormulaEvaluationMode.DISABLED, ["=A2+B2", "=A3+B3"], []),
        (FormulaEvaluationMode.CACHED_ONLY, [29, None], []),
        (FormulaEvaluationMode.CACHED_WITH_FALLBACK, [29, 70], ["Sheet!C3"]),
        (FormulaEvaluationMode.ALWAYS_EVALUATE, [30, 70], ["Sheet!C2", "Sheet!C3"]),
    ],
)
def test_formula_modes(formula_path, mode, expected, references, monkeypatch):
    calls: list[str] = []
    values = {"Sheet!C2": 30, "Sheet!C3": 70}

    def fake_eval(self, cell_ref: str) -> int:
        calls.append(cell_ref)
        return values[cell_ref]

    monkeypatch.setattr(FormulaEngine, "is_available", property(lambda _self: True))
    monkeypatch.setattr(FormulaEngine, "load_workbook", lambda _self, _src: None)
    monkeypatch.setattr(FormulaEngine, "_evaluate_formula", fake_eval)
    with MessyWorkbook(formula_path, formula_config=FormulaConfig(mode=mode)) as workbook:
        cells = [workbook.get_cell("Sheet", row, 3) for row in (2, 3)]
        assert [cell.formula for cell in cells] == ["=A2+B2", "=A3+B3"]
        assert [cell.value for cell in cells] == expected
        assert workbook.get_cell("Sheet", 2, 1).value == 10

        # Bulk reads independently select cached values or formula expressions.
        frame = workbook.to_dataframe()
        assert frame[["a", "b"]].values.tolist() == [[10, 20], [30, 40]]
        assert frame["sum"].iloc[0] == 29
        assert frame["sum"].isna().tolist() == [False, True]
        expressions = workbook.to_dataframe(config=SheetConfig(evaluate_formulas=False))
        assert expressions["sum"].tolist() == ["=A2+B2", "=A3+B3"]
    assert calls == references


@pytest.mark.parametrize(
    ("strategy", "cached", "expected"),
    [
        (CircularRefStrategy.ERROR, 17, CircularReferenceError),
        (CircularRefStrategy.RETURN_CACHED, None, CircularReferenceError),
        (CircularRefStrategy.RETURN_CACHED, 17, 17),
        (CircularRefStrategy.ITERATE, None, 0),
        (CircularRefStrategy.ITERATE, 17, 17),
    ],
)
def test_circular_strategies(strategy, cached, expected, monkeypatch):
    """Resolve A1 -> B1 -> A1 through the public evaluator at each dependency."""
    config = FormulaConfig(mode=FormulaEvaluationMode.ALWAYS_EVALUATE, circular_strategy=strategy)
    monkeypatch.setitem(sys.modules, "formulas", None)
    engine = FormulaEngine(config)

    def resolve(reference):
        if reference == "Sheet!A1":
            return engine.evaluate("Sheet", 1, 2)
        assert reference == "Sheet!B1"
        return engine.evaluate("Sheet", 1, 1, cached_value=cached)

    monkeypatch.setattr(engine, "_evaluate_formula", resolve)
    if expected is CircularReferenceError:
        with pytest.raises(CircularReferenceError) as caught:
            engine.evaluate("Sheet", 1, 1)
        assert caught.value.context["cycle"] == ["Sheet!A1", "Sheet!B1", "Sheet!A1"]
        # A failed cycle must not leave either coordinate marked in progress.
        monkeypatch.setattr(engine, "_evaluate_formula", lambda ref: 42)
        assert engine.evaluate("Sheet", 1, 1) == 42
        assert engine.evaluate("Sheet", 1, 2) == 42
    else:
        assert engine.evaluate("Sheet", 1, 1) == expected


@pytest.mark.parametrize("strict", [False, True])
def test_unsupported_function_policy(tmp_path, monkeypatch, strict):
    path = tmp_path / "unsupported.xlsx"
    wb = openpyxl.Workbook()
    wb.active["D7"] = "=UNKNOWNFUNC(123)"
    wb.save(path)
    wb.close()

    monkeypatch.setitem(sys.modules, "formulas", None)
    config = FormulaConfig(raise_on_unsupported=strict, unsupported_value="unresolved")
    with MessyWorkbook(path, formula_config=config) as workbook:
        if strict:
            with pytest.raises(UnsupportedFunctionError) as caught:
                workbook.get_cell("Sheet", 7, 4)
            assert caught.value.context["cell_ref"] == "Sheet!D7"
        else:
            cell = workbook.get_cell("Sheet", 7, 4)
            assert cell.value == "unresolved"
            assert cell.formula == "=UNKNOWNFUNC(123)"


def test_cached_reads_do_not_initialize_the_formula_engine(
    tmp_path, monkeypatch, set_formula_cache
):
    """Cached-only and cached-with-fallback reads with saved values must not instantiate FormulaEngine."""
    path = tmp_path / "cached.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Amount", "Total"])
    wb.active.append([12, "=A2*2"])
    wb.save(path)
    wb.close()
    set_formula_cache(path, "B2", "A2*2", 24)

    def unexpected_engine(*args, **kwargs):
        raise AssertionError("Cached reads do not require a formula evaluator")

    monkeypatch.setattr("messy_xlsx.workbook.FormulaEngine", unexpected_engine)
    for mode in (FormulaEvaluationMode.CACHED_ONLY, FormulaEvaluationMode.CACHED_WITH_FALLBACK):
        with MessyWorkbook(path, formula_config=FormulaConfig(mode=mode)) as workbook:
            assert workbook.to_dataframe()["total"].iloc[0] == 24
            assert workbook.get_cell("Sheet", 2, 2).value == 24
