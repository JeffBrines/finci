"""Deterministic Financial CI test suite runner across all v1 test kinds."""
from __future__ import annotations

import math
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from finci.bindings import ResolvedBinding, resolve_all_bindings, resolve_binding
from finci.calc import (
    CachedCalcEngine,
    CalcEngine,
    EvalOutcome,
    get_recalc_engine,
)
from finci.expr import evaluate_assertion, extract_identifiers
from finci.graph import FormulaGraph, build_formula_graph
from finci.schema import (
    CellFailure,
    RunReport,
    TestResult,
    TestSpec,
    TestSuite,
)
from finci.structural import builtin_structural_results, run_structural_check
from finci.workbook import (
    WorkbookModel,
    canonical_ref,
    is_excel_error,
    is_numeric,
    load_model,
)


def _lookup_binding(
    name: str,
    resolved: dict[str, ResolvedBinding],
    wb: WorkbookModel,
) -> ResolvedBinding:
    if name in resolved:
        return resolved[name]
    # Allow direct cell reference like 'BS!E42:P42' inline in a test
    if "!" in name or name in wb.defined_names:
        return resolve_binding(wb, name, name)
    raise KeyError(f"Concept '{name}' is not defined in bindings")


def _select_period_index(binding: ResolvedBinding, period: str | int | None) -> int:
    if period is None:
        return 0
    if isinstance(period, int):
        if period < 0 or period >= len(binding.cells):
            raise IndexError(
                f"Period index {period} out of range for '{binding.concept}' (len={len(binding.cells)})"
            )
        return period
    target = str(period).strip().lower()
    for idx, p in enumerate(binding.periods):
        if p is not None and p.strip().lower() == target:
            return idx
    raise KeyError(
        f"Period {period!r} not found in '{binding.concept}' (available: {binding.periods})"
    )


def _read_cell_numeric(
    values: dict[tuple[str, str], Any],
    wb: WorkbookModel,
    key: tuple[str, str],
) -> tuple[float | None, str | None]:
    """Read numeric value from evaluated map; return (value, error_reason)."""
    val = values.get(key)
    if val is None:
        return None, f"Cell {canonical_ref(key[0], key[1])} has no value (missing cache or unevaluated)"
    if is_excel_error(val):
        return None, f"Cell {canonical_ref(key[0], key[1])} evaluated to Excel error {val}"
    if not is_numeric(val):
        return None, f"Cell {canonical_ref(key[0], key[1])} is non-numeric ({val!r})"
    fval = float(val)
    if not math.isfinite(fval):
        return None, f"Cell {canonical_ref(key[0], key[1])} is non-finite ({fval!r})"
    return fval, None


def _is_dollar_format(number_format: str | None) -> bool:
    if not number_format:
        return True
    fmt = number_format.lower()
    if "%" in fmt or "x" in fmt:
        return False
    return True


def _run_expression_test(
    spec: TestSpec,
    expression: str,
    wb: WorkbookModel,
    resolved: dict[str, ResolvedBinding],
    values: dict[tuple[str, str], Any],
    engine_name: str,
) -> TestResult:
    t0 = time.perf_counter()
    ident_names = extract_identifiers(expression)
    try:
        ident_bindings = {name: _lookup_binding(name, resolved, wb) for name in ident_names}
    except Exception as exc:
        return _make_error_result(spec, str(exc), engine_name, t0)

    # Determine iteration length
    vector_lengths = {
        name: len(b.cells) for name, b in ident_bindings.items() if len(b.cells) > 1
    }
    if spec.for_each == "period" or vector_lengths:
        if len(set(vector_lengths.values())) > 1:
            return _make_error_result(
                spec,
                f"Misaligned binding lengths in '{expression}': {vector_lengths}",
                engine_name,
                t0,
            )
        n_periods = next(iter(vector_lengths.values())) if vector_lengths else 1
    else:
        n_periods = 1

    primary_binding = next(iter(ident_bindings.values())) if ident_bindings else None
    failures: list[CellFailure] = []

    for idx in range(n_periods):
        env: dict[str, float] = {}
        cell_missing_err: tuple[tuple[str, str], str] | None = None
        for name, binding in ident_bindings.items():
            key = binding.cells[0] if binding.is_scalar else binding.cells[idx]
            num, err = _read_cell_numeric(values, wb, key)
            if err is not None:
                cell_missing_err = (key, err)
                break
            assert num is not None
            env[name] = num

        anchor_key = (
            (primary_binding.cells[0] if primary_binding.is_scalar else primary_binding.cells[idx])
            if primary_binding
            else (wb.sheet_names[0], "A1")
        )
        period_label = (
            primary_binding.periods[0 if primary_binding.is_scalar else idx]
            if primary_binding
            else None
        )
        anchor_cell = wb.get_cell(*anchor_key)

        if cell_missing_err is not None:
            bad_key, err_msg = cell_missing_err
            bad_cell = wb.get_cell(*bad_key)
            failures.append(
                CellFailure(
                    sheet=bad_key[0],
                    cell=bad_key[1],
                    period=wb.period_for_cell(*bad_key) or period_label,
                    expected="numeric value",
                    actual=values.get(bad_key),
                    formula=bad_cell.formula if bad_cell else None,
                    message=err_msg,
                )
            )
            continue

        try:
            outcome = evaluate_assertion(
                expression,
                env,
                tolerance=spec.tolerance,
                rel_tolerance=spec.rel_tolerance,
            )
        except Exception as exc:
            failures.append(
                CellFailure(
                    sheet=anchor_key[0],
                    cell=anchor_key[1],
                    period=period_label,
                    formula=anchor_cell.formula if anchor_cell else None,
                    message=f"Evaluation error: {exc}",
                )
            )
            continue

        if not outcome.passed:
            dollar_impact = (
                abs(outcome.delta)
                if _is_dollar_format(anchor_cell.number_format if anchor_cell else None)
                else None
            )
            failures.append(
                CellFailure(
                    sheet=anchor_key[0],
                    cell=anchor_key[1],
                    period=period_label,
                    expected=round(outcome.right_value, 6),
                    actual=round(outcome.left_value, 6),
                    delta=round(outcome.delta, 6),
                    dollar_impact=round(dollar_impact, 2) if dollar_impact is not None else None,
                    formula=anchor_cell.formula if anchor_cell else None,
                    message=outcome.message,
                )
            )

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return TestResult(
        id=spec.id,
        title=spec.title,
        kind=spec.kind,
        severity=spec.severity,
        status="pass" if not failures else "fail",
        origin=spec.origin,
        approved_by=spec.approved_by,
        approved_on=spec.approved_on,
        engine_used=engine_name,
        duration_ms=elapsed_ms,
        summary=(
            f"Passed across {n_periods} period(s)"
            if not failures
            else f"Failed in {len(failures)}/{n_periods} period(s)"
        ),
        failures=failures,
    )


def _run_bounds_test(
    spec: TestSpec,
    wb: WorkbookModel,
    resolved: dict[str, ResolvedBinding],
    values: dict[tuple[str, str], Any],
    engine_name: str,
) -> TestResult:
    if spec.expr:
        return _run_expression_test(spec, spec.expr, wb, resolved, values, engine_name)

    t0 = time.perf_counter()
    assert spec.target is not None
    try:
        binding = _lookup_binding(spec.target, resolved, wb)
    except Exception as exc:
        return _make_error_result(spec, str(exc), engine_name, t0)

    indices = (
        [_select_period_index(binding, spec.period)]
        if spec.period is not None
        else list(range(len(binding.cells)))
    )
    failures: list[CellFailure] = []
    for idx in indices:
        key = binding.cells[idx]
        period_label = binding.periods[idx]
        cell = wb.get_cell(*key)
        val, err = _read_cell_numeric(values, wb, key)
        if err is not None:
            failures.append(
                CellFailure(
                    sheet=key[0],
                    cell=key[1],
                    period=period_label,
                    actual=values.get(key),
                    formula=cell.formula if cell else None,
                    message=err,
                )
            )
            continue
        assert val is not None
        if spec.min is not None and val < spec.min - spec.tolerance:
            delta = val - spec.min
            failures.append(
                CellFailure(
                    sheet=key[0],
                    cell=key[1],
                    period=period_label,
                    expected=f">= {spec.min}",
                    actual=round(val, 6),
                    delta=round(delta, 6),
                    formula=cell.formula if cell else None,
                    message=f"{val:,.4f} is below minimum {spec.min:,.4f}",
                )
            )
        if spec.max is not None and val > spec.max + spec.tolerance:
            delta = val - spec.max
            failures.append(
                CellFailure(
                    sheet=key[0],
                    cell=key[1],
                    period=period_label,
                    expected=f"<= {spec.max}",
                    actual=round(val, 6),
                    delta=round(delta, 6),
                    formula=cell.formula if cell else None,
                    message=f"{val:,.4f} exceeds maximum {spec.max:,.4f}",
                )
            )

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return TestResult(
        id=spec.id,
        title=spec.title,
        kind=spec.kind,
        severity=spec.severity,
        status="pass" if not failures else "fail",
        origin=spec.origin,
        approved_by=spec.approved_by,
        approved_on=spec.approved_on,
        engine_used=engine_name,
        duration_ms=elapsed_ms,
        summary=(
            f"All {len(indices)} value(s) within bounds"
            if not failures
            else f"{len(failures)}/{len(indices)} value(s) out of bounds"
        ),
        failures=failures,
    )


def _run_source_reconciliation_test(
    spec: TestSpec,
    wb: WorkbookModel,
    resolved: dict[str, ResolvedBinding],
    values: dict[tuple[str, str], Any],
    engine_name: str,
) -> TestResult:
    t0 = time.perf_counter()
    assert spec.target is not None and spec.expected is not None
    try:
        binding = _lookup_binding(spec.target, resolved, wb)
    except Exception as exc:
        return _make_error_result(spec, str(exc), engine_name, t0)

    pairs: list[tuple[int, float]] = []
    try:
        if isinstance(spec.expected, (int, float)):
            idx = _select_period_index(binding, spec.period)
            pairs.append((idx, float(spec.expected)))
        elif isinstance(spec.expected, list):
            if len(spec.expected) != len(binding.cells):
                return _make_error_result(
                    spec,
                    f"Expected list length ({len(spec.expected)}) does not match binding '{spec.target}' length ({len(binding.cells)})",
                    engine_name,
                    t0,
                )
            pairs = [(i, float(v)) for i, v in enumerate(spec.expected)]
        elif isinstance(spec.expected, dict):
            for p_lbl, exp_val in spec.expected.items():
                idx = _select_period_index(binding, p_lbl)
                pairs.append((idx, float(exp_val)))
    except Exception as exc:
        return _make_error_result(spec, str(exc), engine_name, t0)

    failures: list[CellFailure] = []
    for idx, exp_val in pairs:
        key = binding.cells[idx]
        period_label = binding.periods[idx]
        cell = wb.get_cell(*key)
        actual_val, err = _read_cell_numeric(values, wb, key)
        if err is not None:
            failures.append(
                CellFailure(
                    sheet=key[0],
                    cell=key[1],
                    period=period_label,
                    expected=exp_val,
                    actual=values.get(key),
                    formula=cell.formula if cell else None,
                    message=err,
                )
            )
            continue
        assert actual_val is not None
        delta = actual_val - exp_val
        tol = (
            max(spec.tolerance, spec.rel_tolerance * abs(exp_val))
            if spec.rel_tolerance is not None
            else spec.tolerance
        )
        if abs(delta) > tol:
            dollar_impact = abs(delta) if _is_dollar_format(cell.number_format if cell else None) else None
            src_suffix = f" vs {spec.source_note}" if spec.source_note else ""
            failures.append(
                CellFailure(
                    sheet=key[0],
                    cell=key[1],
                    period=period_label,
                    expected=round(exp_val, 6),
                    actual=round(actual_val, 6),
                    delta=round(delta, 6),
                    dollar_impact=round(dollar_impact, 2) if dollar_impact is not None else None,
                    formula=cell.formula if cell else None,
                    message=(
                        f"Actual {actual_val:,.2f} != expected {exp_val:,.2f}{src_suffix} "
                        f"(delta {delta:+,.2f})"
                    ),
                )
            )

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return TestResult(
        id=spec.id,
        title=spec.title,
        kind=spec.kind,
        severity=spec.severity,
        status="pass" if not failures else "fail",
        origin=spec.origin,
        approved_by=spec.approved_by,
        approved_on=spec.approved_on,
        engine_used=engine_name,
        duration_ms=elapsed_ms,
        summary=(
            f"Reconciled {len(pairs)} figure(s)"
            if not failures
            else f"{len(failures)}/{len(pairs)} reconciliation mismatch(es)"
        ),
        failures=failures,
    )


def _run_sensitivity_test(
    spec: TestSpec,
    wb: WorkbookModel,
    graph: FormulaGraph,
    resolved: dict[str, ResolvedBinding],
    recalc_engine: CalcEngine | None,
) -> TestResult:
    t0 = time.perf_counter()
    assert spec.vary is not None and spec.expect is not None

    if recalc_engine is None or not recalc_engine.supports_overrides:
        return TestResult(
            id=spec.id,
            title=spec.title,
            kind=spec.kind,
            severity=spec.severity,
            status="unsupported",
            origin=spec.origin,
            approved_by=spec.approved_by,
            approved_on=spec.approved_on,
            engine_used="none",
            duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
            summary="No recalculation backend available (install `finci[recalc]` or LibreOffice)",
        )

    try:
        in_binding = _lookup_binding(spec.vary.input, resolved, wb)
        out_binding = _lookup_binding(spec.expect.output, resolved, wb)
    except Exception as exc:
        return _make_error_result(spec, str(exc), recalc_engine.name, t0)

    out_idx = _select_period_index(out_binding, spec.expect.period)
    out_key = out_binding.cells[out_idx]
    out_period = out_binding.periods[out_idx]

    # Flag unsupported functions in the output's dependency cone instead of guessing
    unsupported = recalc_engine.unsupported_functions_for(graph, [out_key])
    if unsupported:
        return TestResult(
            id=spec.id,
            title=spec.title,
            kind=spec.kind,
            severity=spec.severity,
            status="unsupported",
            origin=spec.origin,
            approved_by=spec.approved_by,
            approved_on=spec.approved_on,
            engine_used=recalc_engine.name,
            duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
            unsupported_functions=unsupported,
            summary=(
                f"Output {canonical_ref(*out_key)} depends on unsupported Excel function(s): "
                f"{', '.join(unsupported)}"
            ),
        )

    try:
        if spec.vary.from_value is not None:
            base_overrides = {key: spec.vary.from_value for key in in_binding.cells}
            base_eval = recalc_engine.evaluate(wb, graph, overrides=base_overrides, targets=[out_key])
        else:
            base_eval = recalc_engine.evaluate(wb, graph, targets=[out_key])

        shocked_overrides = {key: spec.vary.to_value for key in in_binding.cells}
        shocked_eval = recalc_engine.evaluate(
            wb, graph, overrides=shocked_overrides, targets=[out_key]
        )
    except Exception as exc:
        return _make_error_result(spec, f"Recalculation error: {exc}", recalc_engine.name, t0)

    base_val, err_b = _read_cell_numeric(base_eval.values, wb, out_key)
    shocked_val, err_s = _read_cell_numeric(shocked_eval.values, wb, out_key)
    if err_b or err_s:
        return _make_error_result(spec, err_b or err_s or "Unable to read output", recalc_engine.name, t0)

    assert base_val is not None and shocked_val is not None
    delta = shocked_val - base_val
    direction = spec.expect.direction
    tol = spec.tolerance

    if direction == "down":
        passed = delta < -tol
    elif direction == "up":
        passed = delta > tol
    elif direction == "non_increasing":
        passed = delta <= tol
    elif direction == "non_decreasing":
        passed = delta >= -tol
    elif direction == "unchanged":
        passed = abs(delta) <= tol
    else:
        passed = False

    if passed and spec.expect.min_delta is not None and abs(delta) < spec.expect.min_delta:
        passed = False
    if passed and spec.expect.max_delta is not None and abs(delta) > spec.expect.max_delta:
        passed = False

    out_cell = wb.get_cell(*out_key)
    failures: list[CellFailure] = []
    if not passed:
        failures.append(
            CellFailure(
                sheet=out_key[0],
                cell=out_key[1],
                period=out_period,
                expected=f"direction '{direction}' from {base_val:,.6g}",
                actual=round(shocked_val, 6),
                delta=round(delta, 6),
                dollar_impact=(
                    round(abs(delta), 2)
                    if _is_dollar_format(out_cell.number_format if out_cell else None)
                    else None
                ),
                formula=out_cell.formula if out_cell else None,
                message=(
                    f"Varying {spec.vary.input} -> {spec.vary.to_value} moved "
                    f"{spec.expect.output} ({canonical_ref(*out_key)}) from {base_val:,.4f} to "
                    f"{shocked_val:,.4f} (delta {delta:+,.4f}); expected direction '{direction}'"
                ),
            )
        )

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return TestResult(
        id=spec.id,
        title=spec.title,
        kind=spec.kind,
        severity=spec.severity,
        status="pass" if passed else "fail",
        origin=spec.origin,
        approved_by=spec.approved_by,
        approved_on=spec.approved_on,
        engine_used=recalc_engine.name,
        duration_ms=elapsed_ms,
        summary=f"{spec.expect.output}: {base_val:,.4f} -> {shocked_val:,.4f} (delta {delta:+,.4f})",
        failures=failures,
        metadata={
            "base_value": round(base_val, 6),
            "shocked_value": round(shocked_val, 6),
            "delta": round(delta, 6),
        },
    )


def _run_scenario_test(
    spec: TestSpec,
    wb: WorkbookModel,
    graph: FormulaGraph,
    resolved: dict[str, ResolvedBinding],
    recalc_engine: CalcEngine | None,
) -> TestResult:
    t0 = time.perf_counter()
    assert spec.overrides is not None
    assertions = list(spec.assertions or [])
    if spec.expr:
        assertions.insert(0, spec.expr)

    if recalc_engine is None or not recalc_engine.supports_overrides:
        return TestResult(
            id=spec.id,
            title=spec.title,
            kind=spec.kind,
            severity=spec.severity,
            status="unsupported",
            origin=spec.origin,
            approved_by=spec.approved_by,
            approved_on=spec.approved_on,
            engine_used="none",
            duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
            summary="No recalculation backend available (install `finci[recalc]` or LibreOffice)",
        )

    # Resolve override cells and target output cells
    override_cells: dict[tuple[str, str], Any] = {}
    target_cells: list[tuple[str, str]] = []
    try:
        for concept, val in spec.overrides.items():
            b = _lookup_binding(concept, resolved, wb)
            for key in b.cells:
                override_cells[key] = val
        for expr in assertions:
            for ident in extract_identifiers(expr):
                target_cells.extend(_lookup_binding(ident, resolved, wb).cells)
    except Exception as exc:
        return _make_error_result(spec, str(exc), recalc_engine.name, t0)

    unsupported = recalc_engine.unsupported_functions_for(graph, target_cells)
    if unsupported:
        return TestResult(
            id=spec.id,
            title=spec.title,
            kind=spec.kind,
            severity=spec.severity,
            status="unsupported",
            origin=spec.origin,
            approved_by=spec.approved_by,
            approved_on=spec.approved_on,
            engine_used=recalc_engine.name,
            duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
            unsupported_functions=unsupported,
            summary=f"Scenario output depends on unsupported Excel function(s): {', '.join(unsupported)}",
        )

    try:
        eval_out = recalc_engine.evaluate(wb, graph, overrides=override_cells, targets=target_cells)
    except Exception as exc:
        return _make_error_result(spec, f"Recalculation error: {exc}", recalc_engine.name, t0)

    all_failures: list[CellFailure] = []
    for expr in assertions:
        sub_res = _run_expression_test(spec, expr, wb, resolved, eval_out.values, recalc_engine.name)
        all_failures.extend(sub_res.failures)

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return TestResult(
        id=spec.id,
        title=spec.title,
        kind=spec.kind,
        severity=spec.severity,
        status="pass" if not all_failures else "fail",
        origin=spec.origin,
        approved_by=spec.approved_by,
        approved_on=spec.approved_on,
        engine_used=recalc_engine.name,
        duration_ms=elapsed_ms,
        summary=(
            f"Scenario passed ({len(assertions)} assertion(s))"
            if not all_failures
            else f"Scenario failed ({len(all_failures)} violation(s))"
        ),
        failures=all_failures,
        metadata={"overrides": spec.overrides},
    )


def _run_regression_test(
    spec: TestSpec,
    wb: WorkbookModel,
    resolved: dict[str, ResolvedBinding],
    values: dict[tuple[str, str], Any],
    engine_name: str,
    suite_dir: Path | None,
) -> TestResult:
    t0 = time.perf_counter()
    assert spec.target is not None
    try:
        binding = _lookup_binding(spec.target, resolved, wb)
    except Exception as exc:
        return _make_error_result(spec, str(exc), engine_name, t0)

    baseline_wb: WorkbookModel | None = None
    if spec.baseline_model:
        bpath = Path(spec.baseline_model)
        if not bpath.is_absolute() and suite_dir is not None:
            bpath = (suite_dir / bpath).resolve()
        if not bpath.exists():
            return _make_error_result(spec, f"Baseline model not found: {bpath}", engine_name, t0)
        baseline_wb = load_model(bpath)

        # If any permitted input changed between baseline and current, regression passes by design
        for input_name in spec.unless_inputs_changed:
            try:
                curr_in = _lookup_binding(input_name, resolved, wb)
                base_in = resolve_binding(baseline_wb, input_name, curr_in.ref)
                for c_key, b_key in zip(curr_in.cells, base_in.cells, strict=True):
                    c_val = values.get(c_key)
                    b_val = baseline_wb.get_value(*b_key)
                    if is_numeric(c_val) and is_numeric(b_val):
                        if abs(float(c_val) - float(b_val)) > 1e-9:
                            return TestResult(
                                id=spec.id,
                                title=spec.title,
                                kind=spec.kind,
                                severity=spec.severity,
                                status="pass",
                                origin=spec.origin,
                                approved_by=spec.approved_by,
                                approved_on=spec.approved_on,
                                engine_used=engine_name,
                                duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
                                summary=f"Permitted input '{input_name}' changed ({b_val} -> {c_val}); regression check waived",
                            )
            except Exception:
                continue

        # Compare target values against baseline_wb
        base_target = resolve_binding(baseline_wb, spec.target, binding.ref)
        indices = (
            [_select_period_index(binding, spec.period)]
            if spec.period is not None
            else list(range(len(binding.cells)))
        )
        failures: list[CellFailure] = []
        for idx in indices:
            key = binding.cells[idx]
            b_key = base_target.cells[idx]
            curr_val, err_c = _read_cell_numeric(values, wb, key)
            base_val = baseline_wb.get_value(*b_key)
            if err_c or not is_numeric(base_val):
                failures.append(
                    CellFailure(
                        sheet=key[0],
                        cell=key[1],
                        period=binding.periods[idx],
                        expected=base_val,
                        actual=values.get(key),
                        message=err_c or f"Baseline cell {canonical_ref(*b_key)} non-numeric",
                    )
                )
                continue
            assert curr_val is not None
            delta = curr_val - float(base_val)
            if abs(delta) > spec.tolerance:
                cell = wb.get_cell(*key)
                failures.append(
                    CellFailure(
                        sheet=key[0],
                        cell=key[1],
                        period=binding.periods[idx],
                        expected=round(float(base_val), 6),
                        actual=round(curr_val, 6),
                        delta=round(delta, 6),
                        dollar_impact=(
                            round(abs(delta), 2)
                            if _is_dollar_format(cell.number_format if cell else None)
                            else None
                        ),
                        formula=cell.formula if cell else None,
                        message=(
                            f"Regression at {canonical_ref(*key)}: changed from {float(base_val):,.2f} "
                            f"to {curr_val:,.2f} (delta {delta:+,.2f}) without permitted input changes"
                        ),
                    )
                )
        return TestResult(
            id=spec.id,
            title=spec.title,
            kind=spec.kind,
            severity=spec.severity,
            status="pass" if not failures else "fail",
            origin=spec.origin,
            approved_by=spec.approved_by,
            approved_on=spec.approved_on,
            engine_used=engine_name,
            duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
            summary="No unexpected regressions" if not failures else f"{len(failures)} regression(s) detected",
            failures=failures,
        )

    # Otherwise compare against inline `expected` snapshot
    return _run_source_reconciliation_test(spec, wb, resolved, values, engine_name)


def _make_error_result(spec: TestSpec, message: str, engine_name: str, t0: float) -> TestResult:
    return TestResult(
        id=spec.id,
        title=spec.title,
        kind=spec.kind,
        severity=spec.severity,
        status="error",
        origin=spec.origin,
        approved_by=spec.approved_by,
        approved_on=spec.approved_on,
        engine_used=engine_name,
        duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
        summary=message,
    )


def run_suite(
    model_path: str | Path,
    suite: TestSuite | None = None,
    *,
    suite_path: str | Path | None = None,
    engine: str = "auto",
    force_recalc: bool = False,
    include_unapproved: bool = False,
    include_builtin_structural: bool | None = None,
) -> RunReport:
    """Execute a Financial CI test suite deterministically against an .xlsx workbook."""
    wb = load_model(model_path)
    graph = build_formula_graph(wb)
    suite_obj = suite or TestSuite(model=str(model_path), include_builtin_structural=True)
    suite_dir = Path(suite_path).resolve().parent if suite_path else None

    warnings: list[str] = []
    resolved, drifts, binding_errors = resolve_all_bindings(wb, suite_obj.bindings)
    warnings.extend(binding_errors)
    for d in drifts:
        warnings.append(
            f"Binding drift on '{d.concept}' ({d.sheet} / '{d.row_label}'): "
            f"stored {d.stored_ref} -> resolved {d.resolved_ref}"
        )

    # Choose Tier 1 (cached) vs Tier 2 (recalc) engine for baseline evaluation
    recalc_engine = get_recalc_engine(engine) if engine != "cached" else None
    use_recalc_for_base = False
    if force_recalc or engine in {"formulas", "libreoffice"}:
        use_recalc_for_base = True
    elif wb.has_missing_cached_values and recalc_engine is not None and recalc_engine.supports_overrides:
        use_recalc_for_base = True
        warnings.append(
            f"Workbook is missing {wb.missing_cache_cells_total}/{wb.formula_cells_total} cached formula "
            f"values; recalculated baseline with '{recalc_engine.name}'."
        )

    base_outcome: EvalOutcome
    if use_recalc_for_base:
        if recalc_engine is None:
            raise RuntimeError(
                f"Requested recalculation engine '{engine}' is not available. "
                "Install `finci[recalc]` (formulas) or LibreOffice."
            )
        base_outcome = recalc_engine.evaluate(wb, graph)
        warnings.extend(base_outcome.warnings)
    else:
        base_outcome = CachedCalcEngine().evaluate(wb, graph)
        warnings.extend(base_outcome.warnings)

    results: list[TestResult] = []
    unapproved_skipped = 0

    run_builtin = (
        include_builtin_structural
        if include_builtin_structural is not None
        else suite_obj.include_builtin_structural
    )
    if run_builtin:
        results.extend(
            builtin_structural_results(wb, graph, values_override=base_outcome.values)
        )

    for spec in suite_obj.tests:
        if not spec.enabled:
            results.append(
                TestResult(
                    id=spec.id,
                    title=spec.title,
                    kind=spec.kind,
                    severity=spec.severity,
                    status="skipped",
                    origin=spec.origin,
                    approved_by=spec.approved_by,
                    approved_on=spec.approved_on,
                    engine_used=base_outcome.engine_name,
                    summary="Disabled in suite",
                )
            )
            continue

        # Enforce "AI proposes, humans approve"
        if not spec.is_approved and not include_unapproved:
            unapproved_skipped += 1
            results.append(
                TestResult(
                    id=spec.id,
                    title=spec.title,
                    kind=spec.kind,
                    severity=spec.severity,
                    status="skipped",
                    origin=spec.origin,
                    engine_used=base_outcome.engine_name,
                    summary="Skipped: AI-proposed test awaiting human approval (set approved_by)",
                )
            )
            continue

        if spec.kind == "identity":
            assert spec.expr is not None
            results.append(
                _run_expression_test(spec, spec.expr, wb, resolved, base_outcome.values, base_outcome.engine_name)
            )
        elif spec.kind == "tie_out":
            expr = spec.expr or f"{spec.left} == {spec.right}"
            results.append(
                _run_expression_test(spec, expr, wb, resolved, base_outcome.values, base_outcome.engine_name)
            )
        elif spec.kind == "bounds":
            results.append(_run_bounds_test(spec, wb, resolved, base_outcome.values, base_outcome.engine_name))
        elif spec.kind == "source_reconciliation":
            results.append(
                _run_source_reconciliation_test(spec, wb, resolved, base_outcome.values, base_outcome.engine_name)
            )
        elif spec.kind == "sensitivity":
            results.append(_run_sensitivity_test(spec, wb, graph, resolved, recalc_engine))
        elif spec.kind == "scenario":
            results.append(_run_scenario_test(spec, wb, graph, resolved, recalc_engine))
        elif spec.kind == "structural":
            t0 = time.perf_counter()
            check_type = spec.check or "all"
            failures = run_structural_check(
                check_type,
                wb,
                graph,
                sheets=spec.sheets,
                ignore_cells=spec.ignore_cells,
                allowed_literals=spec.allowed_literals,
                values_override=base_outcome.values,
            )
            results.append(
                TestResult(
                    id=spec.id,
                    title=spec.title,
                    kind=spec.kind,
                    severity=spec.severity,
                    status="pass" if not failures else "fail",
                    origin=spec.origin,
                    approved_by=spec.approved_by,
                    approved_on=spec.approved_on,
                    engine_used="graph",
                    duration_ms=round((time.perf_counter() - t0) * 1000.0, 2),
                    summary="Clean" if not failures else f"{len(failures)} structural issue(s) found",
                    failures=failures,
                )
            )
        elif spec.kind == "regression":
            results.append(
                _run_regression_test(spec, wb, resolved, base_outcome.values, base_outcome.engine_name, suite_dir)
            )

    passed_count = sum(1 for r in results if r.status == "pass")
    failed_count = sum(1 for r in results if r.status == "fail")
    skipped_count = sum(1 for r in results if r.status == "skipped")
    unsupported_count = sum(1 for r in results if r.status == "unsupported")
    error_count = sum(1 for r in results if r.status == "error")

    impacts = [
        f.dollar_impact
        for r in results
        for f in r.failures
        if f.dollar_impact is not None
    ]

    return RunReport(
        model_path=str(Path(model_path)),
        suite_path=str(suite_path) if suite_path else None,
        ran_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
        engine=base_outcome.engine_name,
        recalc_available=bool(recalc_engine and recalc_engine.supports_overrides),
        passed=(failed_count == 0 and error_count == 0),
        total=len(results),
        passed_count=passed_count,
        failed_count=failed_count,
        skipped_count=skipped_count,
        unsupported_count=unsupported_count,
        error_count=error_count,
        unapproved_skipped_count=unapproved_skipped,
        max_dollar_impact=round(max(impacts), 2) if impacts else None,
        binding_drifts=drifts,
        warnings=warnings,
        results=results,
    )
