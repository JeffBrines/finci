"""Tier 2 calculation engine backed by the Python `formulas` package."""
from __future__ import annotations

import math
import os
import tempfile
import warnings
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from finci.calc.base import CalcEngine, EvalOutcome
from finci.graph import FormulaGraph
from finci.workbook import WorkbookModel, canonical_ref

_SUPPORTED_FNS_CACHE: set[str] | None = None


def _import_formulas():
    os.environ.setdefault("TQDM_DISABLE", "1")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", SyntaxWarning)
        import formulas  # noqa: PLC0415
    return formulas


def _supported_functions() -> set[str]:
    global _SUPPORTED_FNS_CACHE
    if _SUPPORTED_FNS_CACHE is not None:
        return _SUPPORTED_FNS_CACHE
    _import_formulas()
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", SyntaxWarning)
        from formulas.functions import get_functions  # noqa: PLC0415

        _SUPPORTED_FNS_CACHE = {k.upper() for k in get_functions().keys()}
    return _SUPPORTED_FNS_CACHE


def _unwrap_formula_value(raw_obj: Any) -> Any:
    """Extract scalar Python value or Excel error string from a formulas Ranges/array value."""
    val = raw_obj.value if hasattr(raw_obj, "value") else raw_obj
    # Unwrap nested numpy/list 1x1 containers
    for _ in range(4):
        if hasattr(val, "shape"):
            if val.size == 1:
                val = val.flat[0]
            else:
                break
        elif isinstance(val, (list, tuple)) and len(val) == 1:
            val = val[0]
        else:
            break

    # Convert numpy scalar to Python primitive
    if hasattr(val, "item") and not isinstance(val, (bytes, str)):
        try:
            val = val.item()
        except Exception:
            pass

    if val is None or isinstance(val, (bool, str)):
        return val
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return "#NUM!"
        return float(val)
    # Excel error objects (XlError) stringify to '#DIV/0!', '#VALUE!', etc.
    text = str(val)
    if text.startswith("#"):
        return text
    return val


class FormulasCalcEngine(CalcEngine):
    """Independent Python recalculation engine using `formulas`."""

    name = "formulas"
    supports_overrides = True

    def __init__(self) -> None:
        self._compiled_cache: dict[Path, Any] = {}

    def is_available(self) -> bool:
        try:
            _import_formulas()
            return True
        except ImportError:
            return False

    def unsupported_functions_for(
        self,
        graph: FormulaGraph,
        targets: list[tuple[str, str]],
    ) -> list[str]:
        if not self.is_available():
            return []
        supported = _supported_functions()
        upstream_fns = graph.upstream_functions(targets)
        return sorted(fn for fn in upstream_fns if fn not in supported)

    def _compile_model(self, path: Path):
        formulas = _import_formulas()
        if path in self._compiled_cache:
            return self._compiled_cache[path]
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            xl = formulas.ExcelModel().loads(str(path)).finish()
        self._compiled_cache[path] = xl
        return xl

    def _extract_values(
        self,
        wb: WorkbookModel,
        solution: dict[str, Any],
        book_name: str,
        *,
        overrides: dict[tuple[str, str], Any] | None = None,
        targets: list[tuple[str, str]] | None = None,
    ) -> tuple[dict[tuple[str, str], Any], list[str]]:
        values: dict[tuple[str, str], Any] = {}
        unevaluated: list[str] = []
        overrides = overrides or {}
        target_set = set(targets) if targets is not None else None

        # Pre-seed non-formula cells and overrides
        for key, cell in wb.cells.items():
            if not cell.is_formula:
                values[key] = cell.cached_value
        for key, val in overrides.items():
            values[key] = val

        # Build fast lookup keyed by (UPPER_SHEET, UPPER_COORD)
        prefix = f"'[{book_name}]"
        sol_lookup: dict[tuple[str, str], Any] = {}
        for sol_key, sol_val in solution.items():
            if not sol_key.startswith(prefix) or "'!" not in sol_key:
                continue
            sheet_part, coord_part = sol_key[len(prefix) :].split("'!", 1)
            if ":" in coord_part:
                continue
            sol_lookup[(sheet_part.upper(), coord_part.upper())] = sol_val

        for key, cell in wb.cells.items():
            if key in overrides:
                continue
            if not cell.is_formula:
                continue
            sol_entry = sol_lookup.get((cell.sheet.upper(), cell.coord.upper()))
            if sol_entry is None:
                if target_set is None or key in target_set:
                    unevaluated.append(canonical_ref(cell.sheet, cell.coord))
                continue
            values[key] = _unwrap_formula_value(sol_entry)

        return values, sorted(unevaluated)

    def evaluate(
        self,
        wb: WorkbookModel,
        graph: FormulaGraph,
        *,
        overrides: dict[tuple[str, str], Any] | None = None,
        targets: list[tuple[str, str]] | None = None,
    ) -> EvalOutcome:
        if not self.is_available():
            raise RuntimeError(
                "Recalculation requires the 'formulas' package: pip install 'finci[recalc]'"
            )

        check_targets = targets if targets is not None else list(graph.formulas.keys())
        unsupported = self.unsupported_functions_for(graph, check_targets)
        warnings_list: list[str] = []

        if unsupported:
            warnings_list.append(
                f"Unsupported Excel function(s) detected in dependency graph: {', '.join(unsupported)}. "
                "Dependent cells are flagged rather than guessed."
            )

        if not overrides:
            xl = self._compile_model(wb.path)
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                solution = xl.calculate()
            values, unevaluated = self._extract_values(wb, solution, wb.path.name, targets=targets)
            return EvalOutcome(
                engine_name=self.name,
                values=values,
                unsupported_functions=unsupported,
                unevaluated_cells=unevaluated,
                warnings=warnings_list,
            )

        # Try fast in-memory override path when every overridden cell is a non-formula input
        # already present in the compiled model's input/data nodes.
        xl = self._compile_model(wb.path)
        inputs_dict: dict[str, Any] = {}
        can_use_fast_path = True
        dsp_nodes = set(xl.dsp.data_nodes.keys()) if hasattr(xl, "dsp") else set()
        for (sheet, coord), val in overrides.items():
            cell = wb.get_cell(sheet, coord)
            if cell is not None and cell.is_formula:
                can_use_fast_path = False
                break
            fkey = f"'[{wb.path.name}]{sheet.upper()}'!{coord.upper()}"
            if fkey not in dsp_nodes:
                can_use_fast_path = False
                break
            inputs_dict[fkey] = val

        if can_use_fast_path:
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    solution = xl.calculate(inputs=inputs_dict)
                values, unevaluated = self._extract_values(
                    wb, solution, wb.path.name, overrides=overrides, targets=targets
                )
                return EvalOutcome(
                    engine_name=self.name,
                    values=values,
                    unsupported_functions=unsupported,
                    unevaluated_cells=unevaluated,
                    warnings=warnings_list,
                )
            except Exception:
                # Fall through to clean temp-file override evaluation
                pass

        # Safe fallback: clone workbook to temp file, write overridden cells, and recalculate
        formulas = _import_formulas()
        with tempfile.TemporaryDirectory(prefix="finci_recalc_") as td:
            tmp_path = Path(td) / wb.path.name
            owb = load_workbook(wb.path, data_only=False)
            for (sheet, coord), val in overrides.items():
                if sheet not in owb.sheetnames:
                    raise KeyError(f"Override sheet {sheet!r} not found in workbook")
                owb[sheet][coord] = val
            owb.save(tmp_path)
            owb.close()

            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                tmp_xl = formulas.ExcelModel().loads(str(tmp_path)).finish()
                solution = tmp_xl.calculate()

            values, unevaluated = self._extract_values(
                wb, solution, tmp_path.name, overrides=overrides, targets=targets
            )

        return EvalOutcome(
            engine_name=self.name,
            values=values,
            unsupported_functions=unsupported,
            unevaluated_cells=unevaluated,
            warnings=warnings_list,
        )
