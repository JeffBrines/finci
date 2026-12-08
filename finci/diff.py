"""Semantic diff engine between two versions of a financial workbook (.xlsx)."""
from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path

from finci.graph import build_formula_graph
from finci.runner import run_suite
from finci.schema import CellDiff, DiffReport, TestSuite
from finci.workbook import (
    canonical_ref,
    is_excel_error,
    is_numeric,
    load_model,
)


def diff_workbooks(
    old_path: str | Path,
    new_path: str | Path,
    *,
    suite: TestSuite | None = None,
    suite_path: str | Path | None = None,
    engine: str = "auto",
    force_recalc: bool = False,
    value_tol: float = 1e-2,
    top_n_values: int = 20,
) -> DiffReport:
    """Compare two workbook versions for logic changes, rewired references, new hardcodes, and value deltas."""
    old_wb = load_model(old_path)
    new_wb = load_model(new_path)
    old_graph = build_formula_graph(old_wb)
    new_graph = build_formula_graph(new_wb)

    old_sheets = set(old_wb.sheet_names)
    new_sheets = set(new_wb.sheet_names)
    sheets_added = [s for s in new_wb.sheet_names if s not in old_sheets]
    sheets_removed = [s for s in old_wb.sheet_names if s not in new_sheets]
    sheets_compared = [s for s in new_wb.sheet_names if s in old_sheets]

    logic_changes: list[CellDiff] = []
    input_changes: list[CellDiff] = []
    value_deltas: list[CellDiff] = []

    for sheet in sheets_compared:
        old_coords = {c.coord for c in old_wb.sheet_cells(sheet)}
        new_coords = {c.coord for c in new_wb.sheet_cells(sheet)}
        all_coords = sorted(old_coords | new_coords)

        for coord in all_coords:
            oc = old_wb.get_cell(sheet, coord)
            nc = new_wb.get_cell(sheet, coord)
            row_label = new_wb.row_label_for_cell(sheet, coord) or old_wb.row_label_for_cell(sheet, coord)
            period = new_wb.period_for_cell(sheet, coord) or old_wb.period_for_cell(sheet, coord)

            old_f = oc.formula if oc and oc.is_formula else None
            new_f = nc.formula if nc and nc.is_formula else None
            old_v = oc.cached_value if oc else None
            new_v = nc.cached_value if nc else None

            delta: float | None = None
            if is_numeric(old_v) and is_numeric(new_v):
                d = float(new_v) - float(old_v)
                if abs(d) > value_tol:
                    delta = round(d, 4)

            # 1. Error state transitions
            if not is_excel_error(old_v) and is_excel_error(new_v):
                logic_changes.append(
                    CellDiff(
                        sheet=sheet,
                        cell=coord,
                        row_label=row_label,
                        period=period,
                        change_type="error_introduced",
                        severity="critical",
                        old_formula=old_f,
                        new_formula=new_f,
                        old_value=old_v,
                        new_value=new_v,
                        detail=f"Excel error {new_v} introduced at {canonical_ref(sheet, coord)}",
                    )
                )
                continue
            if is_excel_error(old_v) and not is_excel_error(new_v):
                logic_changes.append(
                    CellDiff(
                        sheet=sheet,
                        cell=coord,
                        row_label=row_label,
                        period=period,
                        change_type="error_resolved",
                        severity="low",
                        old_formula=old_f,
                        new_formula=new_f,
                        old_value=old_v,
                        new_value=new_v,
                        detail=f"Excel error {old_v} resolved at {canonical_ref(sheet, coord)}",
                    )
                )
                continue

            # 2. Formula <-> Hardcode / Added / Removed / Changed / Rewired
            if old_f and not new_f:
                if is_numeric(new_v):
                    logic_changes.append(
                        CellDiff(
                            sheet=sheet,
                            cell=coord,
                            row_label=row_label,
                            period=period,
                            change_type="formula_to_hardcode",
                            severity="critical",
                            old_formula=old_f,
                            new_formula=None,
                            old_value=old_v,
                            new_value=new_v,
                            delta=delta,
                            detail=(
                                f"Formula {old_f} replaced with hardcoded value {new_v} "
                                f"at {canonical_ref(sheet, coord)}"
                            ),
                        )
                    )
                else:
                    logic_changes.append(
                        CellDiff(
                            sheet=sheet,
                            cell=coord,
                            row_label=row_label,
                            period=period,
                            change_type="formula_removed",
                            severity="high",
                            old_formula=old_f,
                            new_formula=None,
                            old_value=old_v,
                            new_value=new_v,
                            detail=f"Formula {old_f} removed at {canonical_ref(sheet, coord)}",
                        )
                    )
                continue

            if not old_f and new_f:
                if is_numeric(old_v):
                    logic_changes.append(
                        CellDiff(
                            sheet=sheet,
                            cell=coord,
                            row_label=row_label,
                            period=period,
                            change_type="hardcode_to_formula",
                            severity="medium",
                            old_formula=None,
                            new_formula=new_f,
                            old_value=old_v,
                            new_value=new_v,
                            delta=delta,
                            detail=f"Hardcode {old_v} replaced by formula {new_f} at {canonical_ref(sheet, coord)}",
                        )
                    )
                else:
                    logic_changes.append(
                        CellDiff(
                            sheet=sheet,
                            cell=coord,
                            row_label=row_label,
                            period=period,
                            change_type="formula_added",
                            severity="low",
                            old_formula=None,
                            new_formula=new_f,
                            old_value=old_v,
                            new_value=new_v,
                            detail=f"Formula {new_f} added at {canonical_ref(sheet, coord)}",
                        )
                    )
                continue

            if old_f and new_f:
                if old_f.strip() != new_f.strip():
                    old_info = old_graph.formulas.get((sheet, coord))
                    new_info = new_graph.formulas.get((sheet, coord))
                    old_refs = set(old_info.raw_refs) if old_info else set()
                    new_refs = set(new_info.raw_refs) if new_info else set()
                    added_refs = sorted(new_refs - old_refs)
                    removed_refs = sorted(old_refs - new_refs)
                    rewired = bool(added_refs or removed_refs)
                    logic_changes.append(
                        CellDiff(
                            sheet=sheet,
                            cell=coord,
                            row_label=row_label,
                            period=period,
                            change_type="references_rewired" if rewired else "formula_changed",
                            severity="high",
                            old_formula=old_f,
                            new_formula=new_f,
                            old_value=old_v,
                            new_value=new_v,
                            delta=delta,
                            added_refs=added_refs,
                            removed_refs=removed_refs,
                            detail=(
                                f"Formula references rewired at {canonical_ref(sheet, coord)}: "
                                f"{old_f} -> {new_f}"
                                if rewired
                                else f"Formula changed at {canonical_ref(sheet, coord)}: {old_f} -> {new_f}"
                            ),
                        )
                    )
                elif delta is not None:
                    value_deltas.append(
                        CellDiff(
                            sheet=sheet,
                            cell=coord,
                            row_label=row_label,
                            period=period,
                            change_type="value_changed",
                            severity="low",
                            old_formula=old_f,
                            new_formula=new_f,
                            old_value=old_v,
                            new_value=new_v,
                            delta=delta,
                            detail=f"Computed value shifted by {delta:+,.2f} at {canonical_ref(sheet, coord)}",
                        )
                    )
                continue

            # 3. Non-formula numeric input changes
            if delta is not None:
                input_changes.append(
                    CellDiff(
                        sheet=sheet,
                        cell=coord,
                        row_label=row_label,
                        period=period,
                        change_type="input_changed",
                        severity="medium",
                        old_value=old_v,
                        new_value=new_v,
                        delta=delta,
                        detail=f"Input changed at {canonical_ref(sheet, coord)}: {old_v} -> {new_v} (delta {delta:+,.4g})",
                    )
                )

    severity_rank = {"critical": 0, "high": 1, "medium": 2, "low": 3}
    logic_changes.sort(key=lambda d: (severity_rank[d.severity], d.sheet, d.cell))
    value_deltas.sort(key=lambda d: abs(d.delta or 0.0), reverse=True)

    suite_run = None
    if suite is not None:
        suite_run = run_suite(
            new_path,
            suite,
            suite_path=suite_path,
            engine=engine,
            force_recalc=force_recalc,
        )

    return DiffReport(
        old_model=str(old_path),
        new_model=str(new_path),
        compared_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
        sheets_added=sheets_added,
        sheets_removed=sheets_removed,
        sheets_compared=sheets_compared,
        logic_changes=logic_changes,
        input_changes=input_changes,
        value_changes_count=len(value_deltas),
        top_value_deltas=value_deltas[:top_n_values],
        suite_run=suite_run,
    )
