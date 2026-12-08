"""Tests for deterministic runner across all 8 test kinds, approval gate, and unsupported handling."""
from __future__ import annotations

from pathlib import Path

from finci.runner import run_suite
from finci.schema import TestSpec, TestSuite


def test_v1_example_suite_passes_all_tests(v1_model: Path, example_suite_path: Path) -> None:
    suite = TestSuite.from_yaml_file(example_suite_path)
    report = run_suite(v1_model, suite, suite_path=example_suite_path)
    assert report.passed
    assert report.failed_count == 0
    assert report.error_count == 0
    assert report.unsupported_count == 0
    assert report.passed_count == 11


def test_v2_example_suite_catches_exact_cells_and_45k_impact(
    v2_model: Path, example_suite_path: Path
) -> None:
    suite = TestSuite.from_yaml_file(example_suite_path)
    report = run_suite(v2_model, suite, suite_path=example_suite_path)
    assert not report.passed

    by_id = {r.id: r for r in report.results}
    assert by_id["bs-balances"].status == "fail"
    assert len(by_id["bs-balances"].failures) == 1
    bs_fail = by_id["bs-balances"].failures[0]
    assert bs_fail.sheet == "BS"
    assert bs_fail.cell == "G6"
    assert bs_fail.period == "FY2029"
    assert bs_fail.dollar_impact == 45_000.0
    assert report.max_dollar_impact == 45_000.0

    assert by_id["builtin-no-hardcodes-in-formula-rows"].status == "fail"
    assert [(f.sheet, f.cell) for f in by_id["builtin-no-hardcodes-in-formula-rows"].failures] == [
        ("IS", "E5")
    ]
    assert by_id["builtin-consistent-row-formulas"].status == "fail"
    assert {(f.sheet, f.cell) for f in by_id["builtin-consistent-row-formulas"].failures} == {
        ("IS", "F7"),
        ("BS", "G5"),
    }


def test_human_approval_gate_skips_unapproved_ai_tests(v1_model: Path) -> None:
    suite = TestSuite(
        version=1,
        include_builtin_structural=False,
        bindings={
            "total_assets": "BS!C6:G6",
            "total_liabilities": "BS!C8:G8",
            "total_equity": "BS!C11:G11",
        },
        tests=[
            TestSpec(
                id="unapproved-draft",
                title="AI draft not yet approved",
                kind="identity",
                expr="total_assets == total_liabilities + total_equity",
                for_each="period",
                origin="ai_proposed",
            )
        ],
    )
    rep_default = run_suite(v1_model, suite)
    assert rep_default.skipped_count == 1
    assert rep_default.unapproved_skipped_count == 1
    assert rep_default.results[0].status == "skipped"

    rep_forced = run_suite(v1_model, suite, include_unapproved=True)
    assert rep_forced.passed_count == 1
    assert rep_forced.results[0].status == "pass"


def test_uncached_workbook_auto_falls_back_to_recalc(
    uncached_model: Path, example_suite_path: Path
) -> None:
    suite = TestSuite.from_yaml_file(example_suite_path)
    report = run_suite(uncached_model, suite, suite_path=example_suite_path)
    assert report.passed
    assert report.engine == "formulas"
    assert any("missing" in w.lower() for w in report.warnings)


def test_sensitivity_flags_unsupported_functions_instead_of_guessing(
    unsupported_fn_model: Path,
) -> None:
    suite = TestSuite(
        version=1,
        include_builtin_structural=False,
        bindings={"growth": "Inputs!C2", "out": "Model!C3"},
        tests=[
            TestSpec(
                id="offset-sens",
                title="Sensitivity depending on OFFSET",
                kind="sensitivity",
                vary={"input": "growth", "from": 0.08, "to": 0.02},
                expect={"output": "out", "direction": "down"},
                origin="human",
            )
        ],
    )
    report = run_suite(unsupported_fn_model, suite)
    assert report.unsupported_count == 1
    res = report.results[0]
    assert res.status == "unsupported"
    assert "OFFSET" in res.unsupported_functions


def test_regression_test_with_and_without_permitted_input_change(
    v1_model: Path, v2_model: Path
) -> None:
    # Interest rate changed between v1 (8%) and v2 (9.5%), affecting Net Income
    suite_strict = TestSuite(
        version=1,
        include_builtin_structural=False,
        bindings={"net_income": "IS!C14:G14", "interest_rate": "Inputs!C10"},
        tests=[
            TestSpec(
                id="ni-regression-strict",
                title="Net income unchanged from v1",
                kind="regression",
                target="net_income",
                baseline_model=str(v1_model),
                tolerance=1.0,
                origin="human",
            ),
            TestSpec(
                id="ni-regression-waived",
                title="Net income unchanged unless interest_rate changed",
                kind="regression",
                target="net_income",
                baseline_model=str(v1_model),
                unless_inputs_changed=["interest_rate"],
                tolerance=1.0,
                origin="human",
            ),
        ],
    )
    report = run_suite(v2_model, suite_strict)
    by_id = {r.id: r for r in report.results}
    assert by_id["ni-regression-strict"].status == "fail"
    assert by_id["ni-regression-waived"].status == "pass"
