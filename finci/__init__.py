"""Financial CI: deterministic, human-approved test suites and semantic diffs for financial models."""
from __future__ import annotations

from finci.bindings import ResolvedBinding, resolve_all_bindings, resolve_binding, suggest_bindings
from finci.calc import (
    CachedCalcEngine,
    CalcEngine,
    EvalOutcome,
    FormulasCalcEngine,
    LibreOfficeCalcEngine,
    ParityReport,
    benchmark_recalc_parity,
    get_recalc_engine,
)
from finci.diff import diff_workbooks
from finci.graph import FormulaGraph, build_formula_graph, build_structural_summary
from finci.propose import (
    approve_test,
    build_propose_prompt,
    draft_standard_suite,
    merge_suites,
    parse_llm_proposal,
    propose_tests,
)
from finci.report import (
    render_diff_html,
    render_diff_terminal,
    render_json,
    render_run_html,
    render_run_terminal,
)
from finci.runner import run_suite
from finci.schema import (
    BindingAnchor,
    BindingDrift,
    CellDiff,
    CellFailure,
    DiffReport,
    RunReport,
    TestResult,
    TestSpec,
    TestSuite,
)
from finci.workbook import WorkbookModel, load_model

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "BindingAnchor",
    "BindingDrift",
    "CachedCalcEngine",
    "CalcEngine",
    "CellDiff",
    "CellFailure",
    "DiffReport",
    "EvalOutcome",
    "FormulaGraph",
    "FormulasCalcEngine",
    "LibreOfficeCalcEngine",
    "ParityReport",
    "ResolvedBinding",
    "RunReport",
    "TestResult",
    "TestSpec",
    "TestSuite",
    "WorkbookModel",
    "approve_test",
    "benchmark_recalc_parity",
    "build_formula_graph",
    "build_propose_prompt",
    "build_structural_summary",
    "diff_workbooks",
    "draft_standard_suite",
    "get_recalc_engine",
    "load_model",
    "merge_suites",
    "parse_llm_proposal",
    "propose_tests",
    "render_diff_html",
    "render_diff_terminal",
    "render_json",
    "render_run_html",
    "render_run_terminal",
    "resolve_all_bindings",
    "resolve_binding",
    "run_suite",
    "suggest_bindings",
]
