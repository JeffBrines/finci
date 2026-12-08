"""Tests for swappable calculation engines (Tier 1 cached + Tier 2 formulas) and parity benchmarking."""
from __future__ import annotations

from pathlib import Path

from finci.calc import (
    CachedCalcEngine,
    FormulasCalcEngine,
    benchmark_recalc_parity,
)
from finci.graph import build_formula_graph
from finci.workbook import load_model


def test_cached_engine_reads_saved_values(v1_model: Path) -> None:
    wb = load_model(v1_model)
    graph = build_formula_graph(wb)
    out = CachedCalcEngine().evaluate(wb, graph)
    assert out.engine_name == "cached"
    assert out.unevaluated_cells == []
    assert abs(out.get("IS", "C4") - 10_000_000.0) < 1e-6


def test_formulas_engine_parity_is_100_pct_on_v1(v1_model: Path) -> None:
    wb = load_model(v1_model)
    graph = build_formula_graph(wb)
    eng = FormulasCalcEngine()
    assert eng.is_available()

    parity = benchmark_recalc_parity(wb, graph, eng)
    assert parity.compared_cells > 100
    assert parity.mismatched_cells == 0
    assert parity.unevaluated_cells == 0
    assert parity.parity_pct == 100.0


def test_formulas_engine_evaluates_input_override(v1_model: Path) -> None:
    wb = load_model(v1_model)
    graph = build_formula_graph(wb)
    eng = FormulasCalcEngine()

    base = eng.evaluate(wb, graph, targets=[("Returns", "C9")])
    low = eng.evaluate(wb, graph, overrides={("Inputs", "C4"): 0.02}, targets=[("Returns", "C9")])
    assert low.get("Returns", "C9") < base.get("Returns", "C9")


def test_formulas_engine_flags_unsupported_offset_function(unsupported_fn_model: Path) -> None:
    wb = load_model(unsupported_fn_model)
    graph = build_formula_graph(wb)
    eng = FormulasCalcEngine()
    unsup = eng.unsupported_functions_for(graph, [("Model", "C3")])
    assert "OFFSET" in unsup
