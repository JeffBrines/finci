"""Optional Tier 2 calculation engine backed by headless LibreOffice Calc (`soffice`)."""
from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from finci.calc.base import CalcEngine, EvalOutcome
from finci.graph import FormulaGraph
from finci.workbook import WorkbookModel, canonical_ref


class LibreOfficeCalcEngine(CalcEngine):
    """Recalculates .xlsx workbooks via headless LibreOffice Calc when installed."""

    name = "libreoffice"
    supports_overrides = True

    def __init__(self, timeout_seconds: float = 60.0) -> None:
        self.timeout_seconds = timeout_seconds

    def _binary(self) -> str | None:
        return shutil.which("soffice") or shutil.which("libreoffice")

    def is_available(self) -> bool:
        return self._binary() is not None

    def evaluate(
        self,
        wb: WorkbookModel,
        graph: FormulaGraph,
        *,
        overrides: dict[tuple[str, str], Any] | None = None,
        targets: list[tuple[str, str]] | None = None,
    ) -> EvalOutcome:
        binary = self._binary()
        if not binary:
            raise RuntimeError(
                "LibreOffice recalculation requires 'soffice' or 'libreoffice' on PATH."
            )

        overrides = overrides or {}
        with tempfile.TemporaryDirectory(prefix="finci_lo_") as td:
            td_path = Path(td)
            src_path = td_path / "input.xlsx"
            out_dir = td_path / "out"
            out_dir.mkdir()
            profile_dir = td_path / "profile"

            owb = load_workbook(wb.path, data_only=False)
            for (sheet, coord), val in overrides.items():
                owb[sheet][coord] = val
            owb.save(src_path)
            owb.close()

            cmd = [
                binary,
                f"-env:UserInstallation=file://{profile_dir}",
                "--headless",
                "--norestore",
                "--convert-to",
                "xlsx",
                "--outdir",
                str(out_dir),
                str(src_path),
            ]
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=self.timeout_seconds,
                check=False,
            )
            out_path = out_dir / "input.xlsx"
            if proc.returncode != 0 or not out_path.exists():
                raise RuntimeError(
                    f"LibreOffice recalculation failed (exit {proc.returncode}): {proc.stderr.strip()}"
                )

            recalc_wb = load_workbook(out_path, data_only=True)
            values: dict[tuple[str, str], Any] = {}
            unevaluated: list[str] = []
            target_set = set(targets) if targets is not None else None

            for key, cell in wb.cells.items():
                ws = recalc_wb[cell.sheet]
                val = ws[cell.coord].value
                values[key] = val
                if cell.is_formula and val is None:
                    if target_set is None or key in target_set:
                        unevaluated.append(canonical_ref(cell.sheet, cell.coord))
            recalc_wb.close()

        return EvalOutcome(
            engine_name=self.name,
            values=values,
            unevaluated_cells=sorted(unevaluated),
        )
