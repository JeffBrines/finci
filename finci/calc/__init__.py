"""Calculation engine factory and parity benchmarking utilities."""
from __future__ import annotations

from typing import Any

from finci.calc.base import CalcEngine, EvalOutcome, ParityReport
from finci.calc.cached import CachedCalcEngine
from finci.calc.formulas_engine import FormulasCalcEngine
from finci.calc.libreoffice_engine import LibreOfficeCalcEngine
from finci.graph import FormulaGraph
from finci.workbook import WorkbookModel, canonical_ref, is_numeric

__all__ = [
    "CalcEngine",
    "EvalOutcome",
    "ParityReport",
    "CachedCalcEngine",
    "FormulasCalcEngine",
    "LibreOfficeCalcEngine",
    "get_recalc_engine",
    "benchmark_recalc_parity",
]


def get_recalc_engine(preferred: str = "auto") -> CalcEngine | None:
    """Return an available recalculation engine (or None if none installed)."""
    pref = preferred.lower().strip()
    if pref == "cached":
        return CachedCalcEngine()
    if pref == "formulas":
        eng = FormulasCalcEngine()
        return eng if eng.is_available() else None
    if pref == "libreoffice":
        eng = LibreOfficeCalcEngine()
        return eng if eng.is_available() else None
    if pref == "auto":
        for candidate in (FormulasCalcEngine(), LibreOfficeCalcEngine()):
            if candidate.is_available():
                return candidate
        return None
    raise ValueError(f"Unknown calc engine {preferred!r}; choose 'auto', 'cached', 'formulas', or 'libreoffice'")


def benchmark_recalc_parity(
    wb: WorkbookModel,
    graph: FormulaGraph,
    engine: CalcEngine,
    *,
    rel_tol: float = 1e-4,
    abs_tol: float = 1e-2,
) -> ParityReport:
    """Compare recalculated values from `engine` against Excel's cached values across every formula cell."""
    outcome = engine.evaluate(wb, graph)
    total = 0
    compared = 0
    matched = 0
    mismatched = 0
    unevaluated = 0
    missing_cache = 0
    mismatches: list[dict[str, Any]] = []

    for key, cell in wb.cells.items():
        if not cell.is_formula:
            continue
        total += 1
        saved = cell.cached_value
        if saved is None:
            missing_cache += 1
            continue
        recalc = outcome.values.get(key)
        if recalc is None:
            unevaluated += 1
            mismatches.append({
                "cell": canonical_ref(cell.sheet, cell.coord),
                "formula": cell.formula,
                "saved": saved,
                "recalculated": None,
                "reason": "unevaluated",
            })
            continue
        compared += 1
        if is_numeric(saved) and is_numeric(recalc):
            diff = abs(float(recalc) - float(saved))
            tol = max(abs_tol, rel_tol * abs(float(saved)))
            if diff <= tol:
                matched += 1
            else:
                mismatched += 1
                mismatches.append({
                    "cell": canonical_ref(cell.sheet, cell.coord),
                    "formula": cell.formula,
                    "saved": float(saved),
                    "recalculated": float(recalc),
                    "delta": float(recalc) - float(saved),
                    "reason": "value_mismatch",
                })
        elif str(saved) == str(recalc):
            matched += 1
        else:
            mismatched += 1
            mismatches.append({
                "cell": canonical_ref(cell.sheet, cell.coord),
                "formula": cell.formula,
                "saved": saved,
                "recalculated": recalc,
                "reason": "type_or_string_mismatch",
            })

    parity_pct = (matched / compared * 100.0) if compared > 0 else 100.0
    return ParityReport(
        engine_name=engine.name,
        total_formula_cells=total,
        compared_cells=compared,
        matched_cells=matched,
        mismatched_cells=mismatched,
        unevaluated_cells=unevaluated,
        missing_cache_cells=missing_cache,
        parity_pct=round(parity_pct, 2),
        unsupported_functions=outcome.unsupported_functions,
        mismatches=mismatches,
    )
