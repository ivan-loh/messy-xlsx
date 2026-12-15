"""Formula engine policy, cache isolation and optional evaluator fallbacks."""

import logging
import sys
from types import SimpleNamespace
from unittest.mock import Mock, call

import pytest

from messy_xlsx import MessyWorkbook
from messy_xlsx.formulas import FormulaConfig, FormulaEngine, FormulaEvaluationMode


@pytest.fixture
def evaluators(monkeypatch):
    """Use predictable optional libraries without replacing FormulaEngine's own logic."""
    primary, secondary = Mock(), Mock()
    monkeypatch.setitem(sys.modules, "xlcalculator", primary)
    monkeypatch.setitem(sys.modules, "formulas", secondary)
    model = secondary.ExcelModel.return_value.loads.return_value.finish.return_value
    return primary.Evaluator.return_value.evaluate, model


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
def test_engine_mode_precedence(evaluators, mode, cached, expected, evaluates):
    evaluate, secondary = evaluators
    evaluate.return_value = 24
    engine = FormulaEngine(FormulaConfig(mode=mode))
    engine.load_workbook("primary.xlsx")
    result = engine.evaluate("Data", 7, 28, cached_value=cached)
    assert result == expected
    assert type(result) is type(expected)
    if evaluates:
        evaluate.assert_called_once_with("Data!AB7")
    else:
        evaluate.assert_not_called()
    secondary.calculate.assert_not_called()


def test_cache_is_scoped_to_workbook_sheet_and_coordinate(evaluators):
    evaluate, _ = evaluators
    evaluate.side_effect = [10, 11, 12, 13, 14]
    engine = FormulaEngine()
    engine.load_workbook("one.xlsx")
    assert engine.evaluate("Data", 2, 1) == 10
    assert engine.evaluate("Data", 2, 1) == 10
    assert engine.evaluate("Data", 3, 1) == 11
    assert engine.evaluate("Other", 2, 1) == 12
    engine.clear_cache()
    assert engine.evaluate("Data", 2, 1) == 13
    engine.load_workbook("two.xlsx")
    assert engine.evaluate("Data", 2, 1) == 14
    assert evaluate.call_args_list == [
        call("Data!A2"),
        call("Data!A3"),
        call("Other!A2"),
        call("Data!A2"),
        call("Data!A2"),
    ]


def test_secondary_evaluator_and_unsupported_placeholder(evaluators, caplog):
    evaluate, secondary = evaluators
    evaluate.side_effect = ValueError("unknown function")
    secondary.books = {"book": {"Data": {"B5": SimpleNamespace(value=93)}}}
    engine = FormulaEngine(FormulaConfig(unsupported_value="missing formula"))
    engine.load_workbook("primary.xlsx")
    with caplog.at_level(logging.DEBUG, logger="messy_xlsx.formulas.engine"):
        assert engine.evaluate("Data", 5, 2) == 93
        secondary.calculate.side_effect = ValueError("backend unavailable")
        assert engine.evaluate("Data", 6, 2) == "missing formula"
    assert evaluate.call_args_list == [call("Data!B5"), call("Data!B6")]
    assert secondary.calculate.call_count == 2
    assert any("Data!B5" in msg and "unsupported" in msg for msg in caplog.messages)
    assert any("Data!B6" in msg and "backend unavailable" in msg for msg in caplog.messages)


def test_formula_detection_and_cell_access(messy_xlsx, sample_xlsx):
    config = FormulaConfig(mode=FormulaEvaluationMode.CACHED_ONLY)
    with MessyWorkbook(messy_xlsx, formula_config=config) as workbook:
        assert workbook.get_structure("Report").has_formulas is True
        total = workbook.get_cell("Report", 5, 4)
        assert total.formula == "=B5+C5"
        assert total.value is None
        assert workbook.get_cell("Report", 5, 2).formula is None
    with MessyWorkbook(sample_xlsx, formula_config=config) as workbook:
        assert workbook.get_structure("Data").has_formulas is False
