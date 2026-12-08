"""Safe, deterministic AST expression evaluator for Financial CI assertions (never calls eval)."""
from __future__ import annotations

import ast
import math
from dataclasses import dataclass
from typing import Any

_SAFE_FUNCS: dict[str, Any] = {
    "abs": abs,
    "min": min,
    "max": max,
    "sum": sum,
    "round": round,
}


@dataclass
class ComparisonOutcome:
    """Detailed deterministic verdict from evaluating a comparison expression."""

    passed: bool
    operator: str
    left_value: float
    right_value: float
    delta: float
    message: str


def extract_identifiers(expression: str) -> list[str]:
    """Return ordered unique variable identifiers referenced in `expression` (left-to-right)."""
    tree = ast.parse(expression, mode="eval")
    seen: set[str] = set()
    ordered: list[str] = []

    class _Visitor(ast.NodeVisitor):
        def visit_Name(self, node: ast.Name) -> None:
            if node.id not in _SAFE_FUNCS and node.id not in seen:
                seen.add(node.id)
                ordered.append(node.id)

    _Visitor().visit(tree)
    return ordered


def _eval_arithmetic(node: ast.AST, env: dict[str, Any]) -> Any:
    if isinstance(node, ast.Constant):
        if isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
            return float(node.value)
        raise ValueError(f"Unsupported literal in expression: {node.value!r}")

    if isinstance(node, ast.Name):
        if node.id not in env:
            raise KeyError(f"Unbound concept {node.id!r} in expression")
        val = env[node.id]
        if isinstance(val, list):
            return val
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            if not math.isfinite(float(val)):
                raise ValueError(f"Non-finite value for {node.id!r}: {val!r}")
            return float(val)
        raise ValueError(f"Non-numeric value for {node.id!r}: {val!r}")

    if isinstance(node, ast.UnaryOp):
        operand = _eval_arithmetic(node.operand, env)
        if isinstance(node.op, ast.UAdd):
            return +float(operand)
        if isinstance(node.op, ast.USub):
            return -float(operand)
        raise ValueError(f"Unsupported unary operator: {type(node.op).__name__}")

    if isinstance(node, ast.BinOp):
        left = float(_eval_arithmetic(node.left, env))
        right = float(_eval_arithmetic(node.right, env))
        if isinstance(node.op, ast.Add):
            return left + right
        if isinstance(node.op, ast.Sub):
            return left - right
        if isinstance(node.op, ast.Mult):
            return left * right
        if isinstance(node.op, ast.Div):
            if right == 0.0:
                raise ZeroDivisionError("Division by zero in assertion expression")
            return left / right
        if isinstance(node.op, ast.Pow):
            return left ** right
        raise ValueError(f"Unsupported binary operator: {type(node.op).__name__}")

    if isinstance(node, ast.Call):
        if not isinstance(node.func, ast.Name) or node.func.id not in _SAFE_FUNCS:
            raise ValueError("Only safe math functions (abs, min, max, sum, round) are permitted")
        if node.keywords:
            raise ValueError("Keyword arguments are not supported in assertion expressions")
        fn = _SAFE_FUNCS[node.func.id]
        args = [_eval_arithmetic(arg, env) for arg in node.args]
        result = fn(*args)
        return float(result)

    raise ValueError(f"Unsupported AST node in arithmetic expression: {type(node).__name__}")


def _effective_tol(lhs: float, rhs: float, abs_tol: float, rel_tol: float | None) -> float:
    if rel_tol is None:
        return abs_tol
    return max(abs_tol, rel_tol * max(abs(lhs), abs(rhs)))


def _compare_pair(
    op: ast.cmpop,
    lhs: float,
    rhs: float,
    abs_tol: float,
    rel_tol: float | None,
) -> ComparisonOutcome:
    tol = _effective_tol(lhs, rhs, abs_tol, rel_tol)
    delta = lhs - rhs

    if isinstance(op, ast.Eq):
        passed = abs(delta) <= tol
        sym = "=="
    elif isinstance(op, ast.NotEq):
        passed = abs(delta) > tol
        sym = "!="
    elif isinstance(op, ast.Lt):
        passed = lhs < rhs + tol if tol == 0 else lhs < rhs
        sym = "<"
    elif isinstance(op, ast.LtE):
        passed = lhs <= rhs + tol
        sym = "<="
    elif isinstance(op, ast.Gt):
        passed = lhs > rhs - tol if tol == 0 else lhs > rhs
        sym = ">"
    elif isinstance(op, ast.GtE):
        passed = lhs >= rhs - tol
        sym = ">="
    else:
        raise ValueError(f"Unsupported comparison operator: {type(op).__name__}")

    msg = (
        f"Expected {lhs:,.4f} {sym} {rhs:,.4f} (delta {delta:+,.4f}, tolerance {tol:,.4f})"
        if not passed
        else f"Held: {lhs:,.4f} {sym} {rhs:,.4f}"
    )
    return ComparisonOutcome(
        passed=passed,
        operator=sym,
        left_value=lhs,
        right_value=rhs,
        delta=delta,
        message=msg,
    )


def evaluate_assertion(
    expression: str,
    env: dict[str, Any],
    *,
    tolerance: float = 1e-2,
    rel_tolerance: float | None = None,
) -> ComparisonOutcome:
    """Evaluate a deterministic boolean comparison expression safely with tolerance."""
    tree = ast.parse(expression.strip(), mode="eval")
    body = tree.body

    if isinstance(body, ast.Compare):
        lhs = float(_eval_arithmetic(body.left, env))
        last_outcome: ComparisonOutcome | None = None
        for op, comparator in zip(body.ops, body.comparators, strict=True):
            rhs = float(_eval_arithmetic(comparator, env))
            outcome = _compare_pair(op, lhs, rhs, tolerance, rel_tolerance)
            if not outcome.passed:
                return outcome
            last_outcome = outcome
            lhs = rhs
        assert last_outcome is not None
        return last_outcome

    if isinstance(body, ast.BoolOp):
        outcomes: list[ComparisonOutcome] = []
        for sub in body.values:
            sub_expr = ast.unparse(sub)
            outcomes.append(
                evaluate_assertion(
                    sub_expr,
                    env,
                    tolerance=tolerance,
                    rel_tolerance=rel_tolerance,
                )
            )
        if isinstance(body.op, ast.And):
            for o in outcomes:
                if not o.passed:
                    return o
            return outcomes[-1]
        if isinstance(body.op, ast.Or):
            for o in outcomes:
                if o.passed:
                    return o
            return outcomes[0]

    raise ValueError(
        f"Assertion expression must be a comparison (e.g. 'a == b + c' or 'x <= 6.0'), got: {expression!r}"
    )
