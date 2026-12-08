"""Built-in structural checks over workbook cells and formula dependency graphs.

Designed to be quiet by default: high-signal anomalies only, with explicit ignore lists
and modeling-aware heuristics (e.g., historical actual columns left of projection formulas
are not flagged as hardcode breaks).
"""
from __future__ import annotations

from collections import Counter

from finci.graph import FormulaGraph
from finci.schema import CellFailure, Severity, StructuralCheckType, TestResult
from finci.workbook import (
    CellData,
    WorkbookModel,
    canonical_ref,
    is_excel_error,
    is_numeric,
)

# Common finance modeling constants tolerated inside formulas (0, 1, -1, 12 months, 100%, 365 days, etc.)
DEFAULT_ALLOWED_LITERALS: frozenset[float] = frozenset({
    0.0,
    1.0,
    -1.0,
    2.0,
    3.0,
    4.0,
    12.0,
    52.0,
    100.0,
    360.0,
    365.0,
    366.0,
    1000.0,
})


def _norm_ignore_set(ignore_cells: list[str] | None) -> set[str]:
    return {c.replace("$", "").strip().upper() for c in (ignore_cells or [])}


def _is_ignored(sheet: str, coord: str, ignored: set[str]) -> bool:
    canon = canonical_ref(sheet, coord).upper()
    plain = f"{sheet}!{coord}".upper()
    return canon in ignored or plain in ignored or coord.upper() in ignored


def check_no_errors(
    wb: WorkbookModel,
    *,
    sheets: list[str] | None = None,
    ignore_cells: list[str] | None = None,
    values_override: dict[tuple[str, str], object] | None = None,
) -> list[CellFailure]:
    """Flag every cell evaluating to an Excel error sentinel (#REF!, #DIV/0!, #VALUE!, etc.)."""
    ignored = _norm_ignore_set(ignore_cells)
    target_sheets = set(sheets) if sheets else set(wb.sheet_names)
    failures: list[CellFailure] = []

    for (sheet, coord), cell in sorted(wb.cells.items()):
        if sheet not in target_sheets or _is_ignored(sheet, coord, ignored):
            continue
        val = values_override.get((sheet, coord), cell.cached_value) if values_override else cell.cached_value
        if is_excel_error(val):
            failures.append(
                CellFailure(
                    sheet=sheet,
                    cell=coord,
                    period=wb.period_for_cell(sheet, coord),
                    expected="valid value (no Excel error)",
                    actual=str(val),
                    formula=cell.formula,
                    message=f"Excel error {val} in {canonical_ref(sheet, coord)}",
                )
            )
    return failures


def check_no_hardcodes_in_formula_rows(
    wb: WorkbookModel,
    *,
    sheets: list[str] | None = None,
    ignore_cells: list[str] | None = None,
) -> list[CellFailure]:
    """Flag hardcoded numeric cells sitting inside a projection formula row.

    Quiet heuristic:
    - Skips 'assumptions' sheets (inputs belong there).
    - Requires at least 2 formula cells in the row.
    - Allows leading historical actuals to the left of the first formula column,
      flagging only numeric hardcodes appearing *after* the first formula cell in the row.
    """
    ignored = _norm_ignore_set(ignore_cells)
    target_sheets = set(sheets) if sheets else set(wb.sheet_names)
    failures: list[CellFailure] = []

    for sheet_name in wb.sheet_names:
        if sheet_name not in target_sheets:
            continue
        profile = wb.sheets[sheet_name]
        if profile.block_type == "assumptions" and not sheets:
            continue

        rows_map: dict[int, list[CellData]] = {}
        for cell in wb.sheet_cells(sheet_name):
            if profile.header_row is not None and cell.row == profile.header_row:
                continue
            rows_map.setdefault(cell.row, []).append(cell)

        for row_idx, row_cells in sorted(rows_map.items()):
            ordered = sorted(row_cells, key=lambda c: c.col)
            formula_cols = [c.col for c in ordered if c.is_formula]
            if len(formula_cols) < 2:
                continue
            first_formula_col = min(formula_cols)
            row_label = profile.row_labels.get(row_idx, f"Row {row_idx}")

            for cell in ordered:
                if cell.col <= first_formula_col:
                    continue
                if cell.is_formula or not is_numeric(cell.cached_value):
                    continue
                if _is_ignored(sheet_name, cell.coord, ignored):
                    continue
                failures.append(
                    CellFailure(
                        sheet=sheet_name,
                        cell=cell.coord,
                        period=wb.period_for_cell(sheet_name, cell.coord),
                        expected="formula consistent with row",
                        actual=cell.cached_value,
                        message=(
                            f"Hardcoded value {cell.cached_value:,.4g} inside formula row "
                            f"'{row_label}' at {canonical_ref(sheet_name, cell.coord)}"
                        ),
                    )
                )
    return failures


def check_no_hardcodes_in_formulas(
    wb: WorkbookModel,
    graph: FormulaGraph,
    *,
    sheets: list[str] | None = None,
    ignore_cells: list[str] | None = None,
    allowed_literals: list[float] | None = None,
) -> list[CellFailure]:
    """Flag non-trivial magic numbers embedded inside projection formulas."""
    ignored = _norm_ignore_set(ignore_cells)
    allowed = set(allowed_literals) if allowed_literals is not None else set(DEFAULT_ALLOWED_LITERALS)
    target_sheets = set(sheets) if sheets else set(wb.sheet_names)
    failures: list[CellFailure] = []

    for (sheet_name, coord), finfo in sorted(graph.formulas.items()):
        if sheet_name not in target_sheets or _is_ignored(sheet_name, coord, ignored):
            continue
        if wb.sheets[sheet_name].block_type == "assumptions" and not sheets:
            continue
        bad_literals = [lit for lit in finfo.numeric_literals if lit not in allowed]
        if bad_literals:
            cell = wb.get_cell(sheet_name, coord)
            row_label = wb.row_label_for_cell(sheet_name, coord) or f"Row {cell.row if cell else '?'}"
            failures.append(
                CellFailure(
                    sheet=sheet_name,
                    cell=coord,
                    period=wb.period_for_cell(sheet_name, coord),
                    expected="cell references only (no embedded magic numbers)",
                    actual=bad_literals,
                    formula=finfo.formula,
                    message=(
                        f"Embedded hardcode {bad_literals} inside formula on '{row_label}' "
                        f"at {canonical_ref(sheet_name, coord)}: {finfo.formula}"
                    ),
                )
            )
    return failures


def check_consistent_row_formulas(
    wb: WorkbookModel,
    graph: FormulaGraph,
    *,
    sheets: list[str] | None = None,
    ignore_cells: list[str] | None = None,
) -> list[CellFailure]:
    """Detect cells whose R1C1-normalized formula breaks the dominant pattern across their row.

    Quiet heuristic:
    - Requires >= 3 formula cells on a row.
    - Dominant R1C1 pattern must cover >= 60% of formula cells on the row.
    - Skips an obvious trailing summary/Total column (e.g. header contains 'Total' or 'Sum')
      and skips the leftmost opening-period formula if it's the sole difference (common for
      opening balance links in column 1 of projections).
    """
    ignored = _norm_ignore_set(ignore_cells)
    target_sheets = set(sheets) if sheets else set(wb.sheet_names)
    failures: list[CellFailure] = []

    for sheet_name in wb.sheet_names:
        if sheet_name not in target_sheets:
            continue
        profile = wb.sheets[sheet_name]
        if profile.block_type == "assumptions" and not sheets:
            continue

        rows_formulas: dict[int, list[CellData]] = {}
        for cell in wb.sheet_cells(sheet_name):
            if not cell.is_formula:
                continue
            hdr = (profile.period_headers.get(cell.col) or "").lower()
            if "total" in hdr or "sum" in hdr or "cagr" in hdr or "avg" in hdr:
                continue
            rows_formulas.setdefault(cell.row, []).append(cell)

        for row_idx, fcells in sorted(rows_formulas.items()):
            ordered = sorted(fcells, key=lambda c: c.col)
            if len(ordered) < 3:
                continue

            patterns: list[tuple[CellData, str]] = []
            for c in ordered:
                finfo = graph.formulas.get((sheet_name, c.coord))
                if finfo:
                    patterns.append((c, finfo.r1c1_pattern))

            if len(patterns) < 3:
                continue

            counts = Counter(pat for _, pat in patterns)
            dominant_pat, dominant_count = counts.most_common(1)[0]
            if dominant_count / len(patterns) < 0.60:
                continue

            # Tolerate a distinct opening-column formula:
            # 1) Always exempt the first formula column when the dominant pattern is a
            #    roll-forward referencing a prior column (e.g. C[-1]), since period 1 must
            #    link to opening/historical balances instead.
            # 2) Also tolerate when the first formula column is the sole difference.
            is_rollforward = "C[-" in dominant_pat
            non_dominant = [
                (c, pat)
                for c, pat in patterns
                if pat != dominant_pat and not (is_rollforward and c.col == ordered[0].col)
            ]
            if len(non_dominant) == 1 and non_dominant[0][0].col == ordered[0].col:
                continue

            row_label = profile.row_labels.get(row_idx, f"Row {row_idx}")
            for cell, pat in non_dominant:
                if _is_ignored(sheet_name, cell.coord, ignored):
                    continue
                failures.append(
                    CellFailure(
                        sheet=sheet_name,
                        cell=cell.coord,
                        period=wb.period_for_cell(sheet_name, cell.coord),
                        expected=f"row pattern {dominant_pat}",
                        actual=pat,
                        formula=cell.formula,
                        message=(
                            f"Formula at {canonical_ref(sheet_name, cell.coord)} ('{row_label}') "
                            f"breaks row pattern: got {cell.formula} (R1C1 {pat} vs expected {dominant_pat})"
                        ),
                    )
                )
    return failures


def check_no_circular_references(
    wb: WorkbookModel,
    graph: FormulaGraph,
    *,
    ignore_cells: list[str] | None = None,
) -> list[CellFailure]:
    """Flag circular formula dependency cycles."""
    ignored = _norm_ignore_set(ignore_cells)
    failures: list[CellFailure] = []
    for cycle in graph.circular_cycles:
        if all(c.upper() in ignored for c in cycle):
            continue
        first_ref = cycle[0]
        sheet_part, coord_part = first_ref.split("!", 1)
        sheet_clean = sheet_part.strip("'").replace("''", "'")
        failures.append(
            CellFailure(
                sheet=sheet_clean,
                cell=coord_part,
                expected="acyclic dependency graph",
                actual=" -> ".join(cycle),
                message=f"Circular reference cycle detected ({len(cycle)} cells): {' -> '.join(cycle)}",
            )
        )
    return failures


def run_structural_check(
    check: StructuralCheckType,
    wb: WorkbookModel,
    graph: FormulaGraph,
    *,
    sheets: list[str] | None = None,
    ignore_cells: list[str] | None = None,
    allowed_literals: list[float] | None = None,
    values_override: dict[tuple[str, str], object] | None = None,
) -> list[CellFailure]:
    """Execute one or all structural checks and return cell-level failures."""
    if check == "no_errors":
        return check_no_errors(wb, sheets=sheets, ignore_cells=ignore_cells, values_override=values_override)
    if check == "no_hardcodes_in_formula_rows":
        return check_no_hardcodes_in_formula_rows(wb, sheets=sheets, ignore_cells=ignore_cells)
    if check == "no_hardcodes_in_formulas":
        return check_no_hardcodes_in_formulas(
            wb, graph, sheets=sheets, ignore_cells=ignore_cells, allowed_literals=allowed_literals
        )
    if check == "consistent_row_formulas":
        return check_consistent_row_formulas(wb, graph, sheets=sheets, ignore_cells=ignore_cells)
    if check == "no_circular_references":
        return check_no_circular_references(wb, graph, ignore_cells=ignore_cells)
    if check == "all":
        return (
            check_no_errors(wb, sheets=sheets, ignore_cells=ignore_cells, values_override=values_override)
            + check_no_hardcodes_in_formula_rows(wb, sheets=sheets, ignore_cells=ignore_cells)
            + check_consistent_row_formulas(wb, graph, sheets=sheets, ignore_cells=ignore_cells)
        )
    raise ValueError(f"Unknown structural check: {check!r}")


def builtin_structural_results(
    wb: WorkbookModel,
    graph: FormulaGraph,
    *,
    values_override: dict[tuple[str, str], object] | None = None,
) -> list[TestResult]:
    """Run the default quiet built-in structural checks for a workbook."""
    specs: list[tuple[str, str, StructuralCheckType, Severity]] = [
        ("builtin-no-errors", "No Excel error values (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A)", "no_errors", "critical"),
        (
            "builtin-no-hardcodes-in-formula-rows",
            "No hardcoded numbers injected inside formula rows",
            "no_hardcodes_in_formula_rows",
            "high",
        ),
        (
            "builtin-consistent-row-formulas",
            "Formulas stay consistent across each projection row",
            "consistent_row_formulas",
            "high",
        ),
    ]
    results: list[TestResult] = []
    for test_id, title, check_type, severity in specs:
        failures = run_structural_check(
            check_type, wb, graph, values_override=values_override
        )
        results.append(
            TestResult(
                id=test_id,
                title=title,
                kind="structural",
                severity=severity,
                status="pass" if not failures else "fail",
                origin="builtin",
                engine_used="graph",
                summary=(
                    "Clean"
                    if not failures
                    else f"{len(failures)} structural issue(s) found"
                ),
                failures=failures,
            )
        )
    return results
