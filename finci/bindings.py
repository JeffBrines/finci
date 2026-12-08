"""Concept-to-cell binding resolver with semantic anchoring, drift detection, and auto-discovery."""
from __future__ import annotations

import re
from dataclasses import dataclass

from openpyxl.utils import column_index_from_string, get_column_letter

from finci.schema import BindingAnchor, BindingDrift, BindingValue
from finci.workbook import (
    WorkbookModel,
    canonical_ref,
    expand_range,
    is_numeric,
    parse_ref,
)


@dataclass
class ResolvedBinding:
    """Concrete cell sequence resolved for a named financial concept."""

    concept: str
    sheet: str
    ref: str
    cells: list[tuple[str, str]]  # [(sheet, coord), ...]
    periods: list[str | None]
    drifted_from: str | None = None

    @property
    def is_scalar(self) -> bool:
        return len(self.cells) == 1


def _normalize_label(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()


def _resolve_semantic_anchor(
    wb: WorkbookModel,
    concept: str,
    anchor: BindingAnchor,
) -> ResolvedBinding:
    assert anchor.sheet and anchor.row_label
    if anchor.sheet not in wb.sheets:
        raise KeyError(f"Binding '{concept}': sheet {anchor.sheet!r} not found in workbook")

    profile = wb.sheets[anchor.sheet]
    target_norm = _normalize_label(anchor.row_label)

    # Exact normalized match first, then substring fallback
    exact_rows = [
        r for r, lbl in profile.row_labels.items() if _normalize_label(lbl) == target_norm
    ]
    if len(exact_rows) == 1:
        matched_row = exact_rows[0]
    elif len(exact_rows) > 1:
        raise ValueError(
            f"Binding '{concept}': row_label {anchor.row_label!r} matched multiple rows "
            f"{exact_rows} on sheet {anchor.sheet!r}"
        )
    else:
        partial_rows = [
            r for r, lbl in profile.row_labels.items() if target_norm in _normalize_label(lbl)
        ]
        if len(partial_rows) == 1:
            matched_row = partial_rows[0]
        elif len(partial_rows) > 1:
            raise ValueError(
                f"Binding '{concept}': ambiguous row_label {anchor.row_label!r} matched rows "
                f"{partial_rows} on sheet {anchor.sheet!r}"
            )
        else:
            raise KeyError(
                f"Binding '{concept}': row_label {anchor.row_label!r} not found on sheet {anchor.sheet!r}"
            )

    # Determine target columns
    cols: list[int] = []
    if anchor.period_headers:
        header_to_col = {
            _normalize_label(hdr): col_idx for col_idx, hdr in profile.period_headers.items()
        }
        for hdr in anchor.period_headers:
            c_idx = header_to_col.get(_normalize_label(hdr))
            if c_idx is None:
                raise KeyError(
                    f"Binding '{concept}': period header {hdr!r} not found on sheet {anchor.sheet!r}"
                )
            cols.append(c_idx)
    elif anchor.cols:
        col_spec = anchor.cols.replace("$", "").strip().upper()
        if ":" in col_spec:
            c1, c2 = col_spec.split(":", 1)
            start_c = column_index_from_string(c1)
            end_c = column_index_from_string(c2)
            cols = list(range(start_c, end_c + 1))
        else:
            cols = [column_index_from_string(col_spec)]
    elif profile.period_headers:
        cols = sorted(profile.period_headers.keys())
    else:
        # Collect all formula/numeric cells on this row
        row_cells = sorted(
            (
                c
                for c in wb.sheet_cells(anchor.sheet)
                if c.row == matched_row and (c.is_formula or is_numeric(c.cached_value))
            ),
            key=lambda c: c.col,
        )
        cols = [c.col for c in row_cells]

    if not cols:
        raise ValueError(
            f"Binding '{concept}': no data columns resolved for row {matched_row} on {anchor.sheet!r}"
        )

    coords = [(anchor.sheet, f"{get_column_letter(c)}{matched_row}") for c in cols]
    start_coord = coords[0][1]
    end_coord = coords[-1][1]
    resolved_ref = (
        canonical_ref(anchor.sheet, start_coord)
        if len(coords) == 1
        else canonical_ref(anchor.sheet, f"{start_coord}:{end_coord}")
    )

    drifted_from: str | None = None
    if anchor.ref:
        try:
            s_old, c_old = parse_ref(anchor.ref, default_sheet=anchor.sheet)
            canon_old = canonical_ref(s_old, c_old)
            if canon_old != resolved_ref:
                drifted_from = canon_old
        except ValueError:
            pass

    periods = [profile.period_headers.get(c) for c in cols]
    return ResolvedBinding(
        concept=concept,
        sheet=anchor.sheet,
        ref=resolved_ref,
        cells=coords,
        periods=periods,
        drifted_from=drifted_from,
    )


def resolve_binding(
    wb: WorkbookModel,
    concept: str,
    spec: BindingValue,
) -> ResolvedBinding:
    """Resolve a single named concept binding against `wb`."""
    if isinstance(spec, str):
        # Allow bare defined name if it exists in the workbook
        if "!" not in spec and spec in wb.defined_names:
            sheet, coord = wb.defined_names[spec][0]
            cells = expand_range(sheet, coord)
            return ResolvedBinding(
                concept=concept,
                sheet=sheet,
                ref=canonical_ref(sheet, coord),
                cells=cells,
                periods=[wb.period_for_cell(s, c) for s, c in cells],
            )
        sheet, coord = parse_ref(spec)
        if sheet not in wb.sheets:
            raise KeyError(f"Binding '{concept}': sheet {sheet!r} not found in workbook")
        cells = expand_range(sheet, coord)
        return ResolvedBinding(
            concept=concept,
            sheet=sheet,
            ref=canonical_ref(sheet, coord),
            cells=cells,
            periods=[wb.period_for_cell(s, c) for s, c in cells],
        )

    # BindingAnchor: prefer defined_name -> semantic anchor -> fallback ref
    if spec.defined_name:
        if spec.defined_name not in wb.defined_names:
            raise KeyError(
                f"Binding '{concept}': defined name {spec.defined_name!r} not found in workbook"
            )
        sheet, coord = wb.defined_names[spec.defined_name][0]
        cells = expand_range(sheet, coord)
        resolved_ref = canonical_ref(sheet, coord)
        drifted_from = None
        if spec.ref:
            try:
                s_old, c_old = parse_ref(spec.ref, default_sheet=sheet)
                canon_old = canonical_ref(s_old, c_old)
                if canon_old != resolved_ref:
                    drifted_from = canon_old
            except ValueError:
                pass
        return ResolvedBinding(
            concept=concept,
            sheet=sheet,
            ref=resolved_ref,
            cells=cells,
            periods=[wb.period_for_cell(s, c) for s, c in cells],
            drifted_from=drifted_from,
        )

    if spec.sheet and spec.row_label:
        return _resolve_semantic_anchor(wb, concept, spec)

    assert spec.ref is not None
    return resolve_binding(wb, concept, spec.ref)


def resolve_all_bindings(
    wb: WorkbookModel,
    bindings: dict[str, BindingValue],
) -> tuple[dict[str, ResolvedBinding], list[BindingDrift], list[str]]:
    """Resolve all bindings in a suite, reporting any layout drift or resolution errors."""
    resolved: dict[str, ResolvedBinding] = {}
    drifts: list[BindingDrift] = []
    errors: list[str] = []

    for concept, spec in bindings.items():
        try:
            rb = resolve_binding(wb, concept, spec)
            resolved[concept] = rb
            if rb.drifted_from is not None and isinstance(spec, BindingAnchor):
                drifts.append(
                    BindingDrift(
                        concept=concept,
                        stored_ref=rb.drifted_from,
                        resolved_ref=rb.ref,
                        row_label=spec.row_label or spec.defined_name or concept,
                        sheet=rb.sheet,
                    )
                )
        except Exception as exc:
            errors.append(str(exc))

    return resolved, drifts, errors


# Common financial statement concepts for `finci init` auto-discovery
_CONCEPT_PATTERNS: list[tuple[str, tuple[str, ...], tuple[str, ...]]] = [
    # (concept_name, preferred_blocks, label_patterns)
    ("revenue", ("income_statement", "other"), ("total revenue", "net revenue", "revenue", "sales")),
    ("cogs", ("income_statement", "other"), ("cost of goods sold", "cost of revenue", "cogs")),
    ("gross_profit", ("income_statement", "other"), ("gross profit",)),
    ("ebitda", ("income_statement", "other"), ("adjusted ebitda", "ebitda")),
    ("ebit", ("income_statement", "other"), ("operating income", "ebit")),
    ("interest_expense", ("income_statement", "debt", "other"), ("interest expense",)),
    ("net_income", ("income_statement", "other"), ("net income", "net profit")),
    ("bs_cash", ("balance_sheet",), ("cash and cash equivalents", "cash & equivalents", "cash")),
    ("total_assets", ("balance_sheet",), ("total assets",)),
    ("total_liabilities", ("balance_sheet",), ("total liabilities",)),
    (
        "total_equity",
        ("balance_sheet",),
        ("total equity", "total shareholders equity", "total stockholders equity", "shareholders equity"),
    ),
    (
        "operating_cash_flow",
        ("cash_flow",),
        ("cash flow from operations", "operating cash flow", "cash from operating activities"),
    ),
    ("free_cash_flow", ("cash_flow", "returns", "other"), ("free cash flow", "unlevered free cash flow", "fcf")),
    ("cf_ending_cash", ("cash_flow",), ("ending cash", "closing cash", "ending cash balance")),
    ("ending_debt", ("debt", "balance_sheet"), ("ending debt", "total debt", "ending balance")),
    ("net_leverage", ("debt", "returns", "other"), ("net leverage", "net debt ebitda", "leverage ratio")),
    ("covenant_headroom", ("debt", "other"), ("covenant headroom", "leverage headroom", "minimum cash headroom")),
    ("equity_irr", ("returns",), ("equity irr", "sponsor irr", "irr")),
    ("moic", ("returns",), ("moic", "multiple of invested capital", "equity multiple")),
    ("revenue_growth", ("assumptions", "income_statement"), ("revenue growth", "rev growth", "sales growth")),
]


def suggest_bindings(wb: WorkbookModel) -> dict[str, BindingAnchor]:
    """Heuristically discover standard financial concepts and return anchored bindings."""
    discovered: dict[str, BindingAnchor] = {}

    for concept, preferred_blocks, label_patterns in _CONCEPT_PATTERNS:
        # Order sheets so preferred blocks are checked first
        ordered_sheets = sorted(
            wb.sheet_names,
            key=lambda s: (
                0 if wb.sheets[s].block_type in preferred_blocks else 1,
                wb.sheet_names.index(s),
            ),
        )
        found = False
        for sheet_name in ordered_sheets:
            profile = wb.sheets[sheet_name]
            if wb.sheets[sheet_name].block_type not in preferred_blocks and preferred_blocks != ("other",):
                # Only allow fallback to 'other' if preferred blocks didn't exist at all
                if any(wb.sheets[s].block_type in preferred_blocks for s in wb.sheet_names):
                    continue

            for pat in label_patterns:
                pat_norm = _normalize_label(pat)
                for row_idx, lbl in profile.row_labels.items():
                    if _normalize_label(lbl) == pat_norm:
                        # Find data cells on this row
                        data_cells = sorted(
                            (
                                c
                                for c in wb.sheet_cells(sheet_name)
                                if c.row == row_idx and (c.is_formula or is_numeric(c.cached_value))
                            ),
                            key=lambda c: c.col,
                        )
                        if not data_cells:
                            continue
                        start_col = get_column_letter(data_cells[0].col)
                        end_col = get_column_letter(data_cells[-1].col)
                        cols_str = start_col if start_col == end_col else f"{start_col}:{end_col}"
                        ref_str = (
                            canonical_ref(sheet_name, data_cells[0].coord)
                            if len(data_cells) == 1
                            else canonical_ref(sheet_name, f"{data_cells[0].coord}:{data_cells[-1].coord}")
                        )
                        discovered[concept] = BindingAnchor(
                            ref=ref_str,
                            sheet=sheet_name,
                            row_label=lbl,
                            cols=cols_str,
                        )
                        found = True
                        break
                if found:
                    break
            if found:
                break

    return discovered
