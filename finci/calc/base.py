"""Abstract calculation engine interface for swappable workbook evaluation."""
from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Any

from finci.graph import FormulaGraph
from finci.workbook import WorkbookModel


@dataclass
class EvalOutcome:
    """Result of evaluating a workbook (optionally under input overrides)."""

    engine_name: str
    values: dict[tuple[str, str], Any]
    unsupported_functions: list[str] = field(default_factory=list)
    unevaluated_cells: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def get(self, sheet: str, coord: str) -> Any:
        return self.values.get((sheet, coord.replace("$", "").upper()))


@dataclass
class ParityReport:
    """Comparison of a recalculation engine against Excel's saved cached values."""

    engine_name: str
    total_formula_cells: int
    compared_cells: int
    matched_cells: int
    mismatched_cells: int
    unevaluated_cells: int
    missing_cache_cells: int
    parity_pct: float
    unsupported_functions: list[str] = field(default_factory=list)
    mismatches: list[dict[str, Any]] = field(default_factory=list)


class CalcEngine(ABC):
    """Pluggable calculation backend behind a stable interface."""

    name: str = "base"
    supports_overrides: bool = False

    @abstractmethod
    def is_available(self) -> bool:
        """Return True if this backend's runtime dependency is installed."""

    def unsupported_functions_for(
        self,
        graph: FormulaGraph,
        targets: list[tuple[str, str]],
    ) -> list[str]:
        """Return sorted list of Excel functions in `targets`'s upstream cone not supported by this engine."""
        return []

    @abstractmethod
    def evaluate(
        self,
        wb: WorkbookModel,
        graph: FormulaGraph,
        *,
        overrides: dict[tuple[str, str], Any] | None = None,
        targets: list[tuple[str, str]] | None = None,
    ) -> EvalOutcome:
        """Evaluate the workbook, optionally overriding specified (sheet, coord) inputs."""
