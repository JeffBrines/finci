"""Tests for concept-to-cell bindings, semantic anchoring, layout drift survival, and auto-discovery."""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from finci.bindings import resolve_all_bindings, resolve_binding, suggest_bindings
from finci.schema import BindingAnchor
from finci.workbook import load_model


def test_suggest_bindings_discovers_core_financial_concepts(v1_model: Path) -> None:
    wb = load_model(v1_model)
    discovered = suggest_bindings(wb)
    for key in [
        "revenue",
        "gross_profit",
        "ebitda",
        "net_income",
        "total_assets",
        "total_liabilities",
        "total_equity",
        "bs_cash",
        "cf_ending_cash",
        "net_leverage",
        "covenant_headroom",
        "equity_irr",
        "revenue_growth",
    ]:
        assert key in discovered, f"Expected concept '{key}' to be discovered"
    assert discovered["total_assets"].ref == "BS!C6:G6"
    assert discovered["equity_irr"].ref == "Returns!C9"


def test_semantic_anchor_survives_row_insertion_and_reports_drift(
    v1_model: Path, tmp_path: Path
) -> None:
    shifted_path = tmp_path / "shifted.xlsx"
    owb = load_workbook(v1_model)
    # Insert 2 rows above Row 4 on the Balance Sheet, shifting Total Assets from row 6 -> row 8
    owb["BS"].insert_rows(4, amount=2)
    owb.save(shifted_path)
    owb.close()

    wb = load_model(shifted_path)
    anchor = BindingAnchor(ref="BS!C6:G6", sheet="BS", row_label="Total Assets", cols="C:G")
    resolved, drifts, errors = resolve_all_bindings(wb, {"total_assets": anchor})

    assert not errors
    assert resolved["total_assets"].ref == "BS!C8:G8"
    assert len(drifts) == 1
    assert drifts[0].stored_ref == "BS!C6:G6"
    assert drifts[0].resolved_ref == "BS!C8:G8"


def test_direct_string_and_defined_name_bindings(tmp_path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.workbook.defined_name import DefinedName

    p = tmp_path / "named.xlsx"
    wb_raw = Workbook()
    ws = wb_raw.active
    ws.title = "Inputs"
    ws["D12"] = 0.08
    wb_raw.defined_names.add(DefinedName("RevGrowth", attr_text="Inputs!$D$12"))
    wb_raw.save(p)
    wb_raw.close()

    wb = load_model(p)
    r1 = resolve_binding(wb, "growth_direct", "Inputs!D12")
    r2 = resolve_binding(wb, "growth_named", BindingAnchor(defined_name="RevGrowth"))
    assert r1.cells == [("Inputs", "D12")]
    assert r2.cells == [("Inputs", "D12")]
