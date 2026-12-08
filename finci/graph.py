"""Formula tokenization, dependency graph, cycle detection, R1C1 normalization, and MNPI-safe structural summary."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any

from openpyxl.formula import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string, range_boundaries

from finci.workbook import (
    CellData,
    WorkbookModel,
    canonical_ref,
    expand_range,
    format_sheet_prefix,
)

# Cap range expansion inside dependency graph for huge whole-column refs (e.g. A:A)
_MAX_RANGE_EXPANSION = 5000

_RANGE_TOKEN_RE = re.compile(
    r"^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_ .\-&]+))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$"
)
_SINGLE_COORD_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")


@dataclass
class FormulaInfo:
    """Parsed token metadata for a single formula cell."""

    sheet: str
    coord: str
    formula: str
    functions: set[str] = field(default_factory=set)
    raw_refs: list[str] = field(default_factory=list)
    precedents: list[tuple[str, str]] = field(default_factory=list)
    numeric_literals: list[float] = field(default_factory=list)
    r1c1_pattern: str = ""
    has_unexpanded_large_range: bool = False


def _coord_to_r1c1(coord_token: str, base_row: int, base_col: int) -> str:
    m = _SINGLE_COORD_RE.match(coord_token)
    if not m:
        return coord_token
    col_abs, col_str, row_abs, row_str = m.groups()
    c_idx = column_index_from_string(col_str.upper())
    r_idx = int(row_str)
    r_part = f"R{r_idx}" if row_abs else f"R[{r_idx - base_row}]"
    c_part = f"C{c_idx}" if col_abs else f"C[{c_idx - base_col}]"
    return f"{r_part}{c_part}"


def _range_token_to_r1c1(token_val: str, base_row: int, base_col: int) -> str:
    m = _RANGE_TOKEN_RE.match(token_val.strip())
    if not m:
        return token_val
    quoted_sheet, bare_sheet, coord_part = m.groups()
    sheet = quoted_sheet.replace("''", "'") if quoted_sheet is not None else bare_sheet
    prefix = f"{format_sheet_prefix(sheet)}!" if sheet else ""
    if ":" in coord_part:
        left, right = coord_part.split(":", 1)
        return f"{prefix}{_coord_to_r1c1(left, base_row, base_col)}:{_coord_to_r1c1(right, base_row, base_col)}"
    return f"{prefix}{_coord_to_r1c1(coord_part, base_row, base_col)}"


def parse_formula(
    cell: CellData,
    *,
    defined_names: dict[str, list[tuple[str, str]]] | None = None,
    valid_sheets: set[str] | None = None,
) -> FormulaInfo:
    """Tokenize an Excel formula into functions, cell precedents, numeric literals, and R1C1 signature."""
    formula = cell.formula or ""
    info = FormulaInfo(sheet=cell.sheet, coord=cell.coord, formula=formula)
    if not formula.startswith("="):
        return info

    try:
        tok = Tokenizer(formula)
    except Exception:
        info.r1c1_pattern = formula
        return info

    r1c1_parts: list[str] = ["="]
    seen_precedents: set[tuple[str, str]] = set()
    defined_names = defined_names or {}

    for item in tok.items:
        if item.type == "WHITE-SPACE":
            continue

        if item.type == "FUNC" and item.subtype == "OPEN":
            fn_name = item.value.rstrip("(").upper()
            # Strip Excel _xlfn. compatibility prefixes (e.g. _xlfn.XLOOKUP -> XLOOKUP)
            if fn_name.startswith("_XLFN."):
                fn_name = fn_name[6:]
            if fn_name:
                info.functions.add(fn_name)
            r1c1_parts.append(f"{fn_name}(")
            continue

        if item.type == "OPERAND" and item.subtype == "NUMBER":
            try:
                info.numeric_literals.append(float(item.value))
            except ValueError:
                pass
            r1c1_parts.append(item.value)
            continue

        if item.type == "OPERAND" and item.subtype == "RANGE":
            raw = item.value.strip()
            m = _RANGE_TOKEN_RE.match(raw)
            if m:
                quoted_sheet, bare_sheet, coord_part = m.groups()
                target_sheet = (
                    quoted_sheet.replace("''", "'")
                    if quoted_sheet is not None
                    else (bare_sheet if bare_sheet is not None else cell.sheet)
                )
                clean_coord = coord_part.replace("$", "").upper()
                info.raw_refs.append(canonical_ref(target_sheet, clean_coord))
                r1c1_parts.append(_range_token_to_r1c1(raw, cell.row, cell.col))

                if valid_sheets is None or target_sheet in valid_sheets:
                    if ":" in clean_coord:
                        min_c, min_r, max_c, max_r = range_boundaries(clean_coord)
                        area = (max_c - min_c + 1) * (max_r - min_r + 1)
                        if area > _MAX_RANGE_EXPANSION:
                            info.has_unexpanded_large_range = True
                        else:
                            for ref_pair in expand_range(target_sheet, clean_coord):
                                if ref_pair not in seen_precedents:
                                    seen_precedents.add(ref_pair)
                                    info.precedents.append(ref_pair)
                    else:
                        ref_pair = (target_sheet, clean_coord)
                        if ref_pair not in seen_precedents:
                            seen_precedents.add(ref_pair)
                            info.precedents.append(ref_pair)
            else:
                # Could be a defined name!
                r1c1_parts.append(raw)
                if raw in defined_names:
                    for target_sheet, target_coord in defined_names[raw]:
                        info.raw_refs.append(canonical_ref(target_sheet, target_coord))
                        for ref_pair in expand_range(target_sheet, target_coord):
                            if ref_pair not in seen_precedents:
                                seen_precedents.add(ref_pair)
                                info.precedents.append(ref_pair)
            continue

        r1c1_parts.append(item.value)

    info.r1c1_pattern = "".join(r1c1_parts)
    return info


@dataclass
class FormulaGraph:
    """Whole-workbook formula dependency graph."""

    formulas: dict[tuple[str, str], FormulaInfo]
    precedents: dict[tuple[str, str], list[tuple[str, str]]]
    dependents: dict[tuple[str, str], list[tuple[str, str]]]
    functions_used: dict[str, int]
    circular_cycles: list[list[str]]
    sheet_edges: dict[tuple[str, str], int]  # (source_sheet, target_sheet) -> ref count

    def upstream_cells(self, roots: list[tuple[str, str]]) -> set[tuple[str, str]]:
        """Return all cells in the transitive precedent cone of `roots` (including roots)."""
        visited: set[tuple[str, str]] = set()
        stack = list(roots)
        while stack:
            node = stack.pop()
            if node in visited:
                continue
            visited.add(node)
            for prec in self.precedents.get(node, ()):
                if prec not in visited:
                    stack.append(prec)
        return visited

    def upstream_functions(self, roots: list[tuple[str, str]]) -> dict[str, list[str]]:
        """Map Excel function name -> list of canonical cell refs using it in the upstream cone."""
        cone = self.upstream_cells(roots)
        fn_cells: dict[str, list[str]] = {}
        for node in cone:
            finfo = self.formulas.get(node)
            if finfo:
                for fn in finfo.functions:
                    fn_cells.setdefault(fn, []).append(canonical_ref(node[0], node[1]))
        return fn_cells

    def downstream_cells(self, roots: list[tuple[str, str]]) -> set[tuple[str, str]]:
        """Return all cells downstream of `roots` (excluding roots unless cyclic)."""
        visited: set[tuple[str, str]] = set()
        stack = list(roots)
        while stack:
            node = stack.pop()
            for dep in self.dependents.get(node, ()):
                if dep not in visited:
                    visited.add(dep)
                    stack.append(dep)
        return visited


def _find_cycles(
    adj: dict[tuple[str, str], list[tuple[str, str]]],
) -> list[list[str]]:
    """Iterative Tarjan's strongly connected components algorithm to find circular references."""
    index_counter = 0
    indices: dict[tuple[str, str], int] = {}
    lowlink: dict[tuple[str, str], int] = {}
    on_stack: set[tuple[str, str]] = set()
    stack: list[tuple[str, str]] = []
    cycles: list[list[str]] = []

    for start in adj:
        if start in indices:
            continue
        # Call stack frames: (node, neighbor_iter)
        call_stack: list[tuple[tuple[str, str], int]] = [(start, 0)]
        indices[start] = lowlink[start] = index_counter
        index_counter += 1
        stack.append(start)
        on_stack.add(start)

        while call_stack:
            v, idx = call_stack[-1]
            neighbors = adj.get(v, [])
            if idx < len(neighbors):
                call_stack[-1] = (v, idx + 1)
                w = neighbors[idx]
                if w not in adj:
                    continue
                if w not in indices:
                    indices[w] = lowlink[w] = index_counter
                    index_counter += 1
                    stack.append(w)
                    on_stack.add(w)
                    call_stack.append((w, 0))
                elif w in on_stack:
                    lowlink[v] = min(lowlink[v], indices[w])
            else:
                call_stack.pop()
                if call_stack:
                    parent = call_stack[-1][0]
                    lowlink[parent] = min(lowlink[parent], lowlink[v])
                if lowlink[v] == indices[v]:
                    scc: list[tuple[str, str]] = []
                    while True:
                        w = stack.pop()
                        on_stack.remove(w)
                        scc.append(w)
                        if w == v:
                            break
                    # A cycle is either size > 1 or a self-loop
                    if len(scc) > 1 or (len(scc) == 1 and scc[0] in adj.get(scc[0], [])):
                        cycles.append(sorted(canonical_ref(s, c) for s, c in scc))

    return sorted(cycles)


def build_formula_graph(wb: WorkbookModel) -> FormulaGraph:
    """Parse all formulas in `wb` and build the complete cell-level dependency graph."""
    valid_sheets = set(wb.sheet_names)
    formulas: dict[tuple[str, str], FormulaInfo] = {}
    precedents: dict[tuple[str, str], list[tuple[str, str]]] = {}
    dependents: dict[tuple[str, str], list[tuple[str, str]]] = {}
    functions_used: dict[str, int] = {}
    sheet_edges: dict[tuple[str, str], int] = {}

    for key, cell in wb.cells.items():
        if not cell.is_formula:
            continue
        finfo = parse_formula(cell, defined_names=wb.defined_names, valid_sheets=valid_sheets)
        formulas[key] = finfo
        precedents[key] = finfo.precedents

        for fn in finfo.functions:
            functions_used[fn] = functions_used.get(fn, 0) + 1

        for prec in finfo.precedents:
            dependents.setdefault(prec, []).append(key)
            if prec[0] != key[0]:
                edge = (prec[0], key[0])
                sheet_edges[edge] = sheet_edges.get(edge, 0) + 1

    cycles = _find_cycles(precedents)

    return FormulaGraph(
        formulas=formulas,
        precedents=precedents,
        dependents=dependents,
        functions_used=dict(sorted(functions_used.items())),
        circular_cycles=cycles,
        sheet_edges=sheet_edges,
    )


def build_structural_summary(
    wb: WorkbookModel,
    graph: FormulaGraph,
    *,
    include_sample_values: bool = False,
) -> dict[str, Any]:
    """Build a compact, MNPI-safe structural representation of the workbook.

    By default, NO numeric values are included — only sheet blocks, period headers,
    row labels, cell ranges, formula templates, defined names, and cross-sheet flow.
    """
    sheets_summary: list[dict[str, Any]] = []

    for sheet_name in wb.sheet_names:
        profile = wb.sheets[sheet_name]
        # Organize cells per row for concise row summaries
        rows_map: dict[int, list[CellData]] = {}
        for cell in wb.sheet_cells(sheet_name):
            rows_map.setdefault(cell.row, []).append(cell)

        line_items: list[dict[str, Any]] = []
        for row_idx in sorted(profile.row_labels.keys()):
            label = profile.row_labels[row_idx]
            row_cells = sorted(rows_map.get(row_idx, []), key=lambda c: c.col)
            data_cells = [
                c for c in row_cells
                if c.is_formula or isinstance(c.cached_value, (int, float)) and not isinstance(c.cached_value, bool)
            ]
            if not data_cells:
                continue

            start_coord = data_cells[0].coord
            end_coord = data_cells[-1].coord
            cell_range = (
                canonical_ref(sheet_name, start_coord)
                if start_coord == end_coord
                else canonical_ref(sheet_name, f"{start_coord}:{end_coord}")
            )
            formula_cells = [c for c in data_cells if c.is_formula]
            sample_formula = formula_cells[0].formula if formula_cells else None
            entry: dict[str, Any] = {
                "row": row_idx,
                "label": label,
                "range": cell_range,
                "cell_count": len(data_cells),
                "formula_count": len(formula_cells),
                "kind": "formula" if formula_cells else "input",
            }
            if sample_formula:
                entry["sample_formula"] = sample_formula
            if include_sample_values:
                entry["sample_value"] = data_cells[0].cached_value
            line_items.append(entry)

        sheets_summary.append({
            "name": sheet_name,
            "block": profile.block_type,
            "dimensions": f"{profile.max_row}x{profile.max_col}",
            "formula_count": profile.formula_count,
            "numeric_input_count": profile.numeric_input_count,
            "error_count": profile.error_count,
            "missing_cache_count": profile.missing_cache_count,
            "period_headers": {
                get_column_letter(col_idx): label
                for col_idx, label in sorted(profile.period_headers.items())
            },
            "line_items": line_items,
        })

    return {
        "model_file": wb.path.name,
        "values_stripped": not include_sample_values,
        "sheet_count": len(wb.sheet_names),
        "formula_cells_total": wb.formula_cells_total,
        "missing_cache_cells_total": wb.missing_cache_cells_total,
        "cache_coverage": round(wb.cache_coverage, 4),
        "functions_used": graph.functions_used,
        "circular_cycles_count": len(graph.circular_cycles),
        "defined_names": {
            name: [canonical_ref(s, c) for s, c in dests]
            for name, dests in sorted(wb.defined_names.items())
        },
        "sheet_dependencies": [
            {"from": src, "to": dst, "references": count}
            for (src, dst), count in sorted(graph.sheet_edges.items())
        ],
        "sheets": sheets_summary,
    }
