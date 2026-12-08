"""Tests for workbook ingestion, block classification, formula graph, and MNPI-safe summaries."""
from __future__ import annotations

import json
from pathlib import Path

from finci.graph import build_formula_graph, build_structural_summary
from finci.workbook import load_model


def test_load_model_classifies_blocks_and_periods(v1_model: Path) -> None:
    wb = load_model(v1_model)
    assert wb.sheet_names == ["Inputs", "IS", "Debt", "CF", "BS", "Returns"]
    assert wb.sheets["Inputs"].block_type == "assumptions"
    assert wb.sheets["IS"].block_type == "income_statement"
    assert wb.sheets["Debt"].block_type == "debt"
    assert wb.sheets["CF"].block_type == "cash_flow"
    assert wb.sheets["BS"].block_type == "balance_sheet"
    assert wb.sheets["Returns"].block_type == "returns"

    assert wb.sheets["IS"].period_headers == {3: "FY2025", 4: "FY2026", 5: "FY2027", 6: "FY2028", 7: "FY2029"}
    assert wb.cache_coverage == 1.0
    assert not wb.has_missing_cached_values
    assert wb.get_value("IS", "C4") == 10_000_000.0
    assert wb.get_formula("IS", "D4") == "=C4*(1+Inputs!$C$4)"


def test_uncached_model_flags_missing_cache(uncached_model: Path) -> None:
    wb = load_model(uncached_model)
    assert wb.has_missing_cached_values
    assert wb.cache_coverage == 0.0
    assert wb.missing_cache_cells_total == wb.formula_cells_total


def test_formula_graph_dependencies_and_upstream_functions(v1_model: Path) -> None:
    wb = load_model(v1_model)
    graph = build_formula_graph(wb)
    assert graph.circular_cycles == []
    assert "IF" in graph.functions_used
    assert "MIN" in graph.functions_used
    assert ("Inputs", "IS") in graph.sheet_edges
    assert ("CF", "BS") in graph.sheet_edges

    # Returns!C9 (Equity IRR) should transitively depend on Inputs!C4 (Revenue Growth)
    cone = graph.upstream_cells([("Returns", "C9")])
    assert ("Inputs", "C4") in cone
    assert ("IS", "G8") in cone
    assert ("BS", "G4") in cone


def test_circular_cycle_detection(circular_and_error_model: Path) -> None:
    wb = load_model(circular_and_error_model)
    graph = build_formula_graph(wb)
    assert len(graph.circular_cycles) == 1
    assert set(graph.circular_cycles[0]) == {"Debt!C2", "Debt!C3"}


def test_structural_summary_strips_values_by_default(v1_model: Path) -> None:
    wb = load_model(v1_model)
    graph = build_formula_graph(wb)
    summary = build_structural_summary(wb, graph, include_sample_values=False)
    assert summary["values_stripped"] is True
    serialized = json.dumps(summary)
    # Confidential dollar amounts from the workbook must NOT appear in structure-only summary
    assert "10000000" not in serialized
    assert "sample_value" not in serialized

    with_vals = build_structural_summary(wb, graph, include_sample_values=True)
    assert with_vals["values_stripped"] is False
    assert "sample_value" in json.dumps(with_vals)
