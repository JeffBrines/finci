"""Tests for semantic diff between workbook versions."""
from __future__ import annotations

from pathlib import Path

from finci.diff import diff_workbooks
from finci.schema import TestSuite


def test_diff_detects_hardcode_injection_formula_changes_and_input_delta(
    v1_model: Path, v2_model: Path, example_suite_path: Path
) -> None:
    suite = TestSuite.from_yaml_file(example_suite_path)
    diff = diff_workbooks(v1_model, v2_model, suite=suite, suite_path=example_suite_path)

    logic_map = {(c.sheet, c.cell): c for c in diff.logic_changes}
    assert ("IS", "E5") in logic_map
    assert logic_map[("IS", "E5")].change_type == "formula_to_hardcode"
    assert logic_map[("IS", "E5")].severity == "critical"

    assert ("IS", "F7") in logic_map
    assert logic_map[("IS", "F7")].change_type == "formula_changed"

    assert ("BS", "G5") in logic_map
    assert logic_map[("BS", "G5")].change_type == "formula_changed"

    # Inputs!C10 Interest Rate bumped from 0.08 -> 0.095
    input_map = {(c.sheet, c.cell): c for c in diff.input_changes}
    assert ("Inputs", "C10") in input_map
    assert abs((input_map[("Inputs", "C10")].delta or 0.0) - 0.015) < 1e-6

    # Embedded suite rerun ran on v2 and flagged failures
    assert diff.suite_run is not None
    assert not diff.suite_run.passed
    assert diff.suite_run.max_dollar_impact == 45_000.0
