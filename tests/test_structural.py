"""Tests for quiet, finance-aware structural checks."""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook

from finci.graph import build_formula_graph
from finci.structural import (
    check_consistent_row_formulas,
    check_no_circular_references,
    check_no_errors,
    check_no_hardcodes_in_formula_rows,
    check_no_hardcodes_in_formulas,
)
from finci.workbook import load_model


def test_clean_v1_model_has_zero_structural_failures(v1_model: Path) -> None:
    wb = load_model(v1_model)
    graph = build_formula_graph(wb)
    assert check_no_errors(wb) == []
    assert check_no_hardcodes_in_formula_rows(wb) == []
    assert check_no_hardcodes_in_formulas(wb, graph) == []
    assert check_consistent_row_formulas(wb, graph) == []
    assert check_no_circular_references(wb, graph) == []


def test_v2_model_catches_hardcode_and_row_breaks_without_false_alarms(v2_model: Path) -> None:
    wb = load_model(v2_model)
    graph = build_formula_graph(wb)

    row_hardcodes = check_no_hardcodes_in_formula_rows(wb)
    assert [(f.sheet, f.cell) for f in row_hardcodes] == [("IS", "E5")]

    embedded = check_no_hardcodes_in_formulas(wb, graph)
    assert {(f.sheet, f.cell) for f in embedded} == {("IS", "F7"), ("BS", "G5")}

    # Opening-period BS!C5 roll-forward must NOT be flagged even when BS!G5 breaks!
    pattern_breaks = check_consistent_row_formulas(wb, graph)
    assert {(f.sheet, f.cell) for f in pattern_breaks} == {("IS", "F7"), ("BS", "G5")}


def test_historical_actuals_left_of_projections_are_not_flagged(tmp_path: Path) -> None:
    """[Actual, Actual, Formula, Formula, Formula] is normal FP&A layout — must stay quiet."""
    p = tmp_path / "hist_proj.xlsx"
    wb_raw = Workbook()
    ws = wb_raw.active
    ws.title = "IS"
    ws["B2"] = "Line"
    for col, hdr in zip(["C", "D", "E", "F", "G"], ["FY23A", "FY24A", "FY25E", "FY26E", "FY27E"], strict=True):
        ws[f"{col}2"] = hdr
    ws["B3"] = "Revenue"
    ws["C3"] = 100.0
    ws["D3"] = 110.0
    ws["E3"] = "=D3*1.1"
    ws["F3"] = "=E3*1.1"
    ws["G3"] = "=F3*1.1"
    wb_raw.save(p)
    wb_raw.close()

    wb = load_model(p)
    assert check_no_hardcodes_in_formula_rows(wb) == []


def test_errors_and_circulars_detected(circular_and_error_model: Path) -> None:
    wb = load_model(circular_and_error_model)
    graph = build_formula_graph(wb)
    errs = check_no_errors(wb)
    assert len(errs) == 1
    assert errs[0].sheet == "Debt" and errs[0].cell == "C4"

    circs = check_no_circular_references(wb, graph)
    assert len(circs) == 1
