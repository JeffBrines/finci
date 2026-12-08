"""Workbook ingestion via openpyxl (formulas + cached values), address parsing, and block classification."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string, range_boundaries

EXCEL_ERROR_TOKENS = frozenset({
    "#DIV/0!",
    "#N/A",
    "#NAME?",
    "#NULL!",
    "#NUM!",
    "#REF!",
    "#VALUE!",
    "#CALC!",
    "#SPILL!",
    "#GETTING_DATA",
})

# Heuristic keywords for labeling standard financial model blocks/tabs
BLOCK_KEYWORDS: dict[str, tuple[str, ...]] = {
    "assumptions": (
        "assumption",
        "input",
        "driver",
        "control",
        "case",
        "scenario",
        "setup",
        "cover",
    ),
    "income_statement": (
        "income statement",
        "p&l",
        "pnl",
        "profit & loss",
        "profit and loss",
        "statement of operations",
        "operating model",
        "revenue",
        "ebitda",
        "gross profit",
        "is",
    ),
    "balance_sheet": (
        "balance sheet",
        "total assets",
        "total liabilities",
        "shareholders' equity",
        "stockholders' equity",
        "retained earnings",
        "bs",
    ),
    "cash_flow": (
        "cash flow",
        "cfs",
        "cf",
        "operating cash flow",
        "free cash flow",
        "ending cash",
        "cash from operations",
    ),
    "debt": (
        "debt",
        "credit",
        "revolver",
        "term loan",
        "covenant",
        "borrowing base",
        "interest expense",
        "amortization",
        "leverage",
    ),
    "returns": (
        "return",
        "irr",
        "moic",
        "lbo",
        "sources & uses",
        "sources and uses",
        "valuation",
        "dcf",
        "exit",
        "waterfall",
    ),
    "working_capital": (
        "working capital",
        "nwc",
        "accounts receivable",
        "accounts payable",
        "inventory",
        "dso",
        "dpo",
        "dio",
    ),
}

_PERIOD_RE = re.compile(
    r"^(?:"
    r"(?:FY|CY|Y|Year\s*)?\d{2,4}[AEFBP]?"
    r"|Q[1-4][\s'\-]*\d{2,4}[AEF]?"
    r"|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[\s'\-]*\d{2,4}"
    r"|\d{4}-\d{2}(?:-\d{2})?"
    r"|Month\s*\d+|M\d{1,2}|Period\s*\d+|Yr\s*\d+|Year\s*\d+|LTM|NTM|PF|Entry|Exit|Close"
    r")$",
    re.IGNORECASE,
)

_CELL_REF_RE = re.compile(
    r"^(?:(?:'([^']+)'|([A-Za-z0-9_ .\-&]+))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$"
)


def is_excel_error(value: Any) -> bool:
    """Return True if a cell value is an Excel error sentinel."""
    return isinstance(value, str) and value.strip().upper() in EXCEL_ERROR_TOKENS


def is_numeric(value: Any) -> bool:
    """Return True for ints/floats (excluding booleans)."""
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def format_sheet_prefix(sheet: str) -> str:
    """Format sheet name with quotes only when needed."""
    if re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", sheet):
        return sheet
    escaped = sheet.replace("'", "''")
    return f"'{escaped}'"


def canonical_ref(sheet: str, coord: str) -> str:
    """Return canonical 'Sheet!A1' (or \"'My Sheet'!A1\") string without $ signs."""
    clean_coord = coord.replace("$", "").upper()
    return f"{format_sheet_prefix(sheet)}!{clean_coord}"


def parse_ref(ref: str, default_sheet: str | None = None) -> tuple[str, str]:
    """Parse 'Sheet!E42:P42' or \"'Income Statement'!E4\" into (sheet_name, clean_coord)."""
    text = ref.strip()
    m = _CELL_REF_RE.match(text)
    if not m:
        raise ValueError(f"Invalid Excel cell/range reference: {ref!r}")
    quoted_sheet, bare_sheet, coord = m.groups()
    sheet = quoted_sheet.replace("''", "'") if quoted_sheet is not None else bare_sheet
    if sheet is None:
        if default_sheet is None:
            raise ValueError(f"Reference {ref!r} has no sheet name and no default sheet provided")
        sheet = default_sheet
    return sheet, coord.replace("$", "").upper()


def expand_range(sheet: str, coord: str) -> list[tuple[str, str]]:
    """Expand a cell or rectangular range into ordered (sheet, 'E42') coordinates."""
    if ":" not in coord:
        return [(sheet, coord.replace("$", "").upper())]
    min_col, min_row, max_col, max_row = range_boundaries(coord)
    cells: list[tuple[str, str]] = []
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cells.append((sheet, f"{get_column_letter(c)}{r}"))
    return cells


@dataclass
class CellData:
    """Dual representation of one Excel cell (formula + cached value)."""

    sheet: str
    coord: str
    row: int
    col: int
    formula: str | None = None
    cached_value: Any = None
    number_format: str | None = None

    @property
    def is_formula(self) -> bool:
        return isinstance(self.formula, str) and self.formula.startswith("=")

    @property
    def canonical(self) -> str:
        return canonical_ref(self.sheet, self.coord)


@dataclass
class SheetProfile:
    """Inferred structural metadata for a single worksheet."""

    name: str
    block_type: str
    max_row: int
    max_col: int
    formula_count: int
    numeric_input_count: int
    error_count: int
    missing_cache_count: int
    header_row: int | None = None
    period_headers: dict[int, str] = field(default_factory=dict)  # col_idx -> header label
    row_labels: dict[int, str] = field(default_factory=dict)  # row_idx -> label text


@dataclass
class WorkbookModel:
    """Loaded representation of an .xlsx workbook with formulas, cached values, and metadata."""

    path: Path
    sheet_names: list[str]
    cells: dict[tuple[str, str], CellData]  # (sheet, 'A1') -> CellData
    defined_names: dict[str, list[tuple[str, str]]]  # name -> [(sheet, coord_or_range)]
    sheets: dict[str, SheetProfile]
    formula_cells_total: int
    missing_cache_cells_total: int

    def get_cell(self, sheet: str, coord: str) -> CellData | None:
        return self.cells.get((sheet, coord.replace("$", "").upper()))

    def get_value(self, sheet: str, coord: str) -> Any:
        cell = self.get_cell(sheet, coord)
        return cell.cached_value if cell is not None else None

    def get_formula(self, sheet: str, coord: str) -> str | None:
        cell = self.get_cell(sheet, coord)
        return cell.formula if cell is not None else None

    def sheet_cells(self, sheet: str) -> list[CellData]:
        return [c for (s, _), c in self.cells.items() if s == sheet]

    def period_for_cell(self, sheet: str, coord: str) -> str | None:
        profile = self.sheets.get(sheet)
        if not profile:
            return None
        col_str, _ = coordinate_from_string(coord.replace("$", ""))
        col_idx = column_index_from_string(col_str)
        return profile.period_headers.get(col_idx)

    def row_label_for_cell(self, sheet: str, coord: str) -> str | None:
        profile = self.sheets.get(sheet)
        if not profile:
            return None
        _, row_idx = coordinate_from_string(coord.replace("$", ""))
        return profile.row_labels.get(row_idx)

    @property
    def has_missing_cached_values(self) -> bool:
        return self.formula_cells_total > 0 and self.missing_cache_cells_total > 0

    @property
    def cache_coverage(self) -> float:
        if self.formula_cells_total == 0:
            return 1.0
        return (self.formula_cells_total - self.missing_cache_cells_total) / self.formula_cells_total


def _looks_like_period(val: Any) -> str | None:
    if val is None or isinstance(val, bool):
        return None
    if hasattr(val, "strftime"):
        return val.strftime("%Y-%m")
    if isinstance(val, int) and 1990 <= val <= 2100:
        return str(val)
    if isinstance(val, float) and val.is_integer() and 1990 <= int(val) <= 2100:
        return str(int(val))
    text = str(val).strip()
    if not text or len(text) > 24:
        return None
    if _PERIOD_RE.match(text):
        return text
    return None


def _detect_period_headers(
    cells_by_row: dict[int, list[CellData]],
) -> tuple[int | None, dict[int, str]]:
    """Find the most likely period header row in the top 15 rows of a sheet."""
    best_row: int | None = None
    best_headers: dict[int, str] = {}
    for row_idx in sorted(r for r in cells_by_row if r <= 15):
        found: dict[int, str] = {}
        for cell in cells_by_row[row_idx]:
            raw = cell.cached_value if cell.cached_value is not None else cell.formula
            if isinstance(raw, str) and raw.startswith("="):
                continue
            label = _looks_like_period(raw)
            if label is not None:
                found[cell.col] = label
        if len(found) >= 2 and len(found) > len(best_headers):
            best_row = row_idx
            best_headers = found
    return best_row, best_headers


def _detect_row_labels(
    cells_by_row: dict[int, list[CellData]],
    first_period_col: int | None,
) -> dict[int, str]:
    """Extract primary text row label for each row (from columns before data or cols 1..3)."""
    max_label_col = (first_period_col - 1) if (first_period_col and first_period_col > 1) else 3
    labels: dict[int, str] = {}
    for row_idx, row_cells in cells_by_row.items():
        text_parts: list[str] = []
        for cell in sorted(row_cells, key=lambda c: c.col):
            if cell.col > max_label_col:
                break
            val = cell.cached_value if cell.cached_value is not None else cell.formula
            if isinstance(val, str) and not val.startswith("=") and val.strip():
                text_parts.append(val.strip())
        if text_parts:
            # Prefer the rightmost indented label or join concise prefix
            labels[row_idx] = text_parts[-1]
    return labels


def _classify_sheet(sheet_name: str, row_labels: dict[int, str]) -> str:
    """Classify a worksheet into a standard financial model block."""
    name_low = sheet_name.strip().lower()
    # Exact short tab names first
    exact_map = {
        "is": "income_statement",
        "p&l": "income_statement",
        "pnl": "income_statement",
        "bs": "balance_sheet",
        "cf": "cash_flow",
        "cfs": "cash_flow",
        "inputs": "assumptions",
        "assumptions": "assumptions",
        "debt": "debt",
        "returns": "returns",
        "lbo": "returns",
        "wc": "working_capital",
        "nwc": "working_capital",
    }
    if name_low in exact_map:
        return exact_map[name_low]

    scores: dict[str, int] = {k: 0 for k in BLOCK_KEYWORDS}
    labels_blob = " | ".join(v.lower() for v in row_labels.values())

    for block, keywords in BLOCK_KEYWORDS.items():
        for kw in keywords:
            if len(kw) <= 3:
                # Avoid substring false hits like 'is' inside 'assumptions'
                if re.search(rf"\b{re.escape(kw)}\b", name_low):
                    scores[block] += 4
                continue
            if kw in name_low:
                scores[block] += 5
            if kw in labels_blob:
                scores[block] += 2

    best_block, best_score = max(scores.items(), key=lambda kv: kv[1])
    return best_block if best_score >= 2 else "other"


def load_model(path: str | Path) -> WorkbookModel:
    """Load an .xlsx workbook capturing both formulas and Excel's cached values."""
    wb_path = Path(path).resolve()
    if not wb_path.exists():
        raise FileNotFoundError(f"Workbook not found: {wb_path}")
    if wb_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError(
            f"Unsupported workbook format {wb_path.suffix!r}. Financial CI v1 supports .xlsx/.xlsm."
        )

    wb_formulas = load_workbook(wb_path, data_only=False)
    wb_values = load_workbook(wb_path, data_only=True)

    cells: dict[tuple[str, str], CellData] = {}
    sheets: dict[str, SheetProfile] = {}
    formula_cells_total = 0
    missing_cache_cells_total = 0

    for sheet_name in wb_formulas.sheetnames:
        ws_f = wb_formulas[sheet_name]
        ws_v = wb_values[sheet_name]

        cells_by_row: dict[int, list[CellData]] = {}
        formula_count = 0
        numeric_input_count = 0
        error_count = 0
        missing_cache_count = 0

        max_row = ws_f.max_row or 0
        max_col = ws_f.max_column or 0

        for row_idx in range(1, max_row + 1):
            for col_idx in range(1, max_col + 1):
                cf = ws_f.cell(row=row_idx, column=col_idx)
                cv = ws_v.cell(row=row_idx, column=col_idx)
                raw_f = cf.value
                raw_v = cv.value
                if raw_f is None and raw_v is None:
                    continue

                coord = f"{get_column_letter(col_idx)}{row_idx}"
                is_form = isinstance(raw_f, str) and raw_f.startswith("=")
                formula_str = raw_f if is_form else None
                cached_val = raw_v if is_form else raw_f

                if is_form:
                    formula_count += 1
                    formula_cells_total += 1
                    if cached_val is None:
                        missing_cache_count += 1
                        missing_cache_cells_total += 1
                elif is_numeric(cached_val):
                    numeric_input_count += 1

                if is_excel_error(cached_val):
                    error_count += 1

                cd = CellData(
                    sheet=sheet_name,
                    coord=coord,
                    row=row_idx,
                    col=col_idx,
                    formula=formula_str,
                    cached_value=cached_val,
                    number_format=cf.number_format,
                )
                cells[(sheet_name, coord)] = cd
                cells_by_row.setdefault(row_idx, []).append(cd)

        header_row, period_headers = _detect_period_headers(cells_by_row)
        first_period_col = min(period_headers.keys()) if period_headers else None
        row_labels = _detect_row_labels(cells_by_row, first_period_col)
        block_type = _classify_sheet(sheet_name, row_labels)

        sheets[sheet_name] = SheetProfile(
            name=sheet_name,
            block_type=block_type,
            max_row=max_row,
            max_col=max_col,
            formula_count=formula_count,
            numeric_input_count=numeric_input_count,
            error_count=error_count,
            missing_cache_count=missing_cache_count,
            header_row=header_row,
            period_headers=period_headers,
            row_labels=row_labels,
        )

    defined_names: dict[str, list[tuple[str, str]]] = {}
    for name, defn in wb_formulas.defined_names.items():
        try:
            dests = list(defn.destinations)
        except Exception:
            dests = []
        if dests:
            defined_names[name] = [
                (sheet, coord.replace("$", "").upper())
                for sheet, coord in dests
                if sheet in sheets
            ]

    wb_formulas.close()
    wb_values.close()

    return WorkbookModel(
        path=wb_path,
        sheet_names=list(sheets.keys()),
        cells=cells,
        defined_names=defined_names,
        sheets=sheets,
        formula_cells_total=formula_cells_total,
        missing_cache_cells_total=missing_cache_cells_total,
    )
