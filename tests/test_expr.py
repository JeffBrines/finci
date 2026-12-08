"""Tests for safe deterministic AST assertion evaluator."""
from __future__ import annotations

import pytest

from finci.expr import evaluate_assertion, extract_identifiers


def test_identity_with_tolerance() -> None:
    env = {"total_assets": 1000.40, "total_liabilities": 600.0, "total_equity": 400.0}
    ok = evaluate_assertion("total_assets == total_liabilities + total_equity", env, tolerance=1.0)
    assert ok.passed
    assert abs(ok.delta - 0.40) < 1e-6

    fail = evaluate_assertion("total_assets == total_liabilities + total_equity", env, tolerance=0.1)
    assert not fail.passed


def test_chained_bounds_comparison() -> None:
    assert evaluate_assertion("0.0 <= gross_profit / revenue <= 1.0", {"gross_profit": 60.0, "revenue": 100.0}).passed
    assert not evaluate_assertion("0.0 <= gross_profit / revenue <= 1.0", {"gross_profit": 120.0, "revenue": 100.0}).passed


def test_extract_identifiers_excludes_safe_funcs() -> None:
    idents = extract_identifiers("abs(cf_cash - bs_cash) <= max(1.0, min_tol)")
    assert idents == ["cf_cash", "bs_cash", "min_tol"]


def test_blocks_unsafe_python_expressions() -> None:
    with pytest.raises(ValueError):
        evaluate_assertion("__import__('os').system('echo pwned') == 0", {})
    with pytest.raises(ValueError):
        evaluate_assertion("a.__class__ == 1", {"a": 1.0})
