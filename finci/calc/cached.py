"""Tier 1 calculation engine: Excel's as-saved cached values (zero guesswork, 100% Excel fidelity)."""
from __future__ import annotations

from typing import Any

from finci.calc.base import CalcEngine, EvalOutcome
from finci.graph import FormulaGraph
from finci.workbook import WorkbookModel, canonical_ref


class CachedCalcEngine(CalcEngine):
    """Reads Excel's saved cached values directly for as-saved tests."""

    name = "cached"
    supports_overrides = False

    def is_available(self) -> bool:
        return True

    def evaluate(
        self,
        wb: WorkbookModel,
        graph: FormulaGraph,
        *,
        overrides: dict[tuple[str, str], Any] | None = None,
        targets: list[tuple[str, str]] | None = None,
    ) -> EvalOutcome:
        if overrides:
            raise RuntimeError(
                "CachedCalcEngine cannot evaluate input overrides; "
                "a recalculation backend ('formulas' or 'libreoffice') is required."
            )

        values: dict[tuple[str, str], Any] = {}
        unevaluated: list[str] = []
        warnings: list[str] = []

        target_set = set(targets) if targets is not None else None
        for key, cell in wb.cells.items():
            values[key] = cell.cached_value
            if cell.is_formula and cell.cached_value is None:
                if target_set is None or key in target_set:
                    unevaluated.append(canonical_ref(cell.sheet, cell.coord))

        if unevaluated:
            warnings.append(
                f"{len(unevaluated)} formula cell(s) have no Excel cached value "
                "(common for openpyxl/AI-generated workbooks not yet saved by Excel). "
                "Re-run with --recalc to recalculate."
            )

        return EvalOutcome(
            engine_name=self.name,
            values=values,
            unevaluated_cells=sorted(unevaluated),
            warnings=warnings,
        )
