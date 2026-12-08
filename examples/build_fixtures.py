"""Generate reproducible 3-statement + LBO operating model .xlsx fixtures with live formulas and cached values."""
from __future__ import annotations

import os
import warnings
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def _inject_cached_values(xlsx_path: Path) -> None:
    """Evaluate all formulas in `xlsx_path` and write exact `<v>` cached values into the .xlsx XML.

    openpyxl writes formulas without cached values; injecting exact `<v>` tags makes the fixture
    indistinguishable from a workbook saved by Microsoft Excel.
    """
    os.environ.setdefault("TQDM_DISABLE", "1")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        import formulas

        xl = formulas.ExcelModel().loads(str(xlsx_path)).finish()
        solution = xl.calculate()

    # Map (UPPER_SHEET, UPPER_COORD) -> float/str value
    prefix = f"'[{xlsx_path.name}]"
    computed: dict[tuple[str, str], object] = {}
    for k, v in solution.items():
        if not k.startswith(prefix) or "'!" not in k:
            continue
        sheet_part, coord_part = k[len(prefix) :].split("'!", 1)
        if ":" in coord_part:
            continue
        raw = v.value
        for _ in range(4):
            if hasattr(raw, "shape") and raw.size == 1:
                raw = raw.flat[0]
            elif isinstance(raw, (list, tuple)) and len(raw) == 1:
                raw = raw[0]
            else:
                break
        if hasattr(raw, "item") and not isinstance(raw, (bytes, str)):
            raw = raw.item()
        computed[(sheet_part.upper(), coord_part.upper())] = raw

    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        # Map sheet names -> worksheet xml paths via workbook.xml + rels
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_xml
        }
        r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        target_to_sheet: dict[str, str] = {}
        for sheet_el in wb_xml.findall(f".//{{{ns}}}sheet"):
            name = sheet_el.attrib["name"]
            rid = sheet_el.attrib[f"{{{r_ns}}}id"]
            target = rid_to_target[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            target_to_sheet[target] = name.upper()

        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    for target_path, sheet_upper in target_to_sheet.items():
        if target_path not in entries:
            continue
        root = ET.fromstring(entries[target_path])
        for c_el in root.findall(f".//{{{ns}}}c"):
            f_el = c_el.find(f"{{{ns}}}f")
            if f_el is None:
                continue
            coord = c_el.attrib.get("r", "").upper()
            if (sheet_upper, coord) not in computed:
                continue
            val = computed[(sheet_upper, coord)]
            v_el = c_el.find(f"{{{ns}}}v")
            if v_el is None:
                v_el = ET.SubElement(c_el, f"{{{ns}}}v")
            if isinstance(val, bool):
                c_el.attrib["t"] = "b"
                v_el.text = "1" if val else "0"
            elif isinstance(val, (int, float)):
                c_el.attrib.pop("t", None)
                v_el.text = repr(float(val))
            else:
                sval = str(val)
                if sval.startswith("#"):
                    c_el.attrib["t"] = "e"
                else:
                    c_el.attrib["t"] = "str"
                v_el.text = sval
        entries[target_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(xlsx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for fname, data in entries.items():
            zout.writestr(fname, data)


def build_operating_model(
    output_path: Path,
    *,
    inject_v2_bugs: bool = False,
    populate_cache: bool = True,
) -> Path:
    """Build a complete 3-statement + Debt + LBO Returns operating model workbook."""
    wb = Workbook()
    bold = Font(bold=True)
    money_fmt = "$#,##0"
    pct_fmt = "0.0%"
    mult_fmt = "0.00x"

    # 1. Inputs sheet
    ws_in = wb.active
    ws_in.title = "Inputs"
    ws_in["B2"] = "Model Assumptions"
    ws_in["B2"].font = bold
    ws_in["C2"] = "Base Case"
    ws_in["C2"].font = bold

    inputs_rows = [
        (4, "Revenue Growth", 0.08, pct_fmt),
        (5, "COGS % of Revenue", 0.40, pct_fmt),
        (6, "Opex % of Revenue", 0.30, pct_fmt),
        (7, "Annual D&A", 400_000.0, money_fmt),
        (8, "Annual CapEx", 450_000.0, money_fmt),
        (9, "Tax Rate", 0.25, pct_fmt),
        (10, "Interest Rate", 0.095 if inject_v2_bugs else 0.08, pct_fmt),
        (11, "Annual Principal Repayment", 500_000.0, money_fmt),
        (12, "Max Leverage Covenant", 6.0, mult_fmt),
        (13, "Entry EV / EBITDA Multiple", 8.0, mult_fmt),
        (14, "Exit EV / EBITDA Multiple", 8.0, mult_fmt),
        (15, "Opening Common Equity", 3_500_000.0, money_fmt),
        (16, "Opening Net PP&E", 10_000_000.0, money_fmt),
        (17, "Opening Cash", 1_500_000.0, money_fmt),
        (18, "Opening Debt", 8_000_000.0, money_fmt),
        (19, "FY2025 Actual Revenue", 10_000_000.0, money_fmt),
    ]
    for r, label, val, fmt in inputs_rows:
        ws_in[f"B{r}"] = label
        ws_in[f"C{r}"] = val
        ws_in[f"C{r}"].number_format = fmt

    periods = ["FY2025", "FY2026", "FY2027", "FY2028", "FY2029"]
    cols = [3, 4, 5, 6, 7]  # C..G

    def _init_statement(title: str) -> object:
        ws = wb.create_sheet(title)
        ws["B2"] = title
        ws["B2"].font = bold
        ws["B3"] = "Line Item"
        ws["B3"].font = bold
        for col_idx, p in zip(cols, periods, strict=True):
            cell = ws.cell(row=3, column=col_idx, value=p)
            cell.font = bold
        return ws

    # 2. Income Statement
    ws_is = _init_statement("IS")
    is_labels = [
        (4, "Revenue"),
        (5, "Cost of Goods Sold"),
        (6, "Gross Profit"),
        (7, "Operating Expenses"),
        (8, "EBITDA"),
        (9, "D&A"),
        (10, "EBIT"),
        (11, "Interest Expense"),
        (12, "EBT"),
        (13, "Taxes"),
        (14, "Net Income"),
    ]
    for r, lbl in is_labels:
        ws_is[f"B{r}"] = lbl

    for i, col_idx in enumerate(cols):
        c = get_column_letter(col_idx)
        prev = get_column_letter(col_idx - 1)
        ws_is[f"{c}4"] = "=Inputs!$C$19" if i == 0 else f"={prev}4*(1+Inputs!$C$4)"
        ws_is[f"{c}5"] = f"={c}4*Inputs!$C$5"
        ws_is[f"{c}6"] = f"={c}4-{c}5"
        ws_is[f"{c}7"] = f"={c}4*Inputs!$C$6"
        ws_is[f"{c}8"] = f"={c}6-{c}7"
        ws_is[f"{c}9"] = "=Inputs!$C$7"
        ws_is[f"{c}10"] = f"={c}8-{c}9"
        ws_is[f"{c}11"] = f"=Debt!{c}6"
        ws_is[f"{c}12"] = f"={c}10-{c}11"
        ws_is[f"{c}13"] = f"=IF({c}12>0,{c}12*Inputs!$C$9,0)"
        ws_is[f"{c}14"] = f"={c}12-{c}13"
        for r in range(4, 15):
            ws_is[f"{c}{r}"].number_format = money_fmt

    if inject_v2_bugs:
        # Bug 1: Hardcode injected inside FY2027 COGS formula row
        ws_is["E5"] = 4_600_000.0
        # Bug 2: Row-pattern formula break + embedded plug in FY2028 Opex
        ws_is["F7"] = "=F4*Inputs!$C$6+125000"

    # 3. Debt Schedule
    ws_debt = _init_statement("Debt")
    for r, lbl in [
        (4, "Beginning Debt"),
        (5, "Principal Repayment"),
        (6, "Interest Expense"),
        (7, "Ending Debt"),
        (8, "Net Leverage"),
        (9, "Covenant Headroom"),
    ]:
        ws_debt[f"B{r}"] = lbl

    for i, col_idx in enumerate(cols):
        c = get_column_letter(col_idx)
        prev = get_column_letter(col_idx - 1)
        ws_debt[f"{c}4"] = "=Inputs!$C$18" if i == 0 else f"={prev}7"
        ws_debt[f"{c}5"] = f"=MIN({c}4,Inputs!$C$11)"
        ws_debt[f"{c}6"] = f"={c}4*Inputs!$C$10"
        ws_debt[f"{c}7"] = f"={c}4-{c}5"
        ws_debt[f"{c}8"] = f"=({c}7-BS!{c}4)/IS!{c}8"
        ws_debt[f"{c}9"] = f"=Inputs!$C$12-{c}8"
        for r in range(4, 8):
            ws_debt[f"{c}{r}"].number_format = money_fmt
        ws_debt[f"{c}8"].number_format = mult_fmt
        ws_debt[f"{c}9"].number_format = mult_fmt

    # 4. Cash Flow Statement
    ws_cf = _init_statement("CF")
    for r, lbl in [
        (4, "Net Income"),
        (5, "D&A"),
        (6, "Operating Cash Flow"),
        (7, "CapEx"),
        (8, "Free Cash Flow"),
        (9, "Debt Repayment"),
        (10, "Change in Cash"),
        (11, "Beginning Cash"),
        (12, "Ending Cash"),
    ]:
        ws_cf[f"B{r}"] = lbl

    for i, col_idx in enumerate(cols):
        c = get_column_letter(col_idx)
        prev = get_column_letter(col_idx - 1)
        ws_cf[f"{c}4"] = f"=IS!{c}14"
        ws_cf[f"{c}5"] = f"=IS!{c}9"
        ws_cf[f"{c}6"] = f"={c}4+{c}5"
        ws_cf[f"{c}7"] = "=-Inputs!$C$8"
        ws_cf[f"{c}8"] = f"={c}6+{c}7"
        ws_cf[f"{c}9"] = f"=-Debt!{c}5"
        ws_cf[f"{c}10"] = f"={c}8+{c}9"
        ws_cf[f"{c}11"] = "=Inputs!$C$17" if i == 0 else f"={prev}12"
        ws_cf[f"{c}12"] = f"={c}11+{c}10"
        for r in range(4, 13):
            ws_cf[f"{c}{r}"].number_format = money_fmt

    # 5. Balance Sheet
    ws_bs = _init_statement("BS")
    for r, lbl in [
        (4, "Cash"),
        (5, "Net PP&E"),
        (6, "Total Assets"),
        (7, "Total Debt"),
        (8, "Total Liabilities"),
        (9, "Common Equity"),
        (10, "Retained Earnings"),
        (11, "Total Equity"),
        (12, "Total Liabilities & Equity"),
    ]:
        ws_bs[f"B{r}"] = lbl

    for i, col_idx in enumerate(cols):
        c = get_column_letter(col_idx)
        prev = get_column_letter(col_idx - 1)
        ws_bs[f"{c}4"] = f"=CF!{c}12"
        ws_bs[f"{c}5"] = (
            "=Inputs!$C$16+Inputs!$C$8-IS!C9"
            if i == 0
            else f"={prev}5+Inputs!$C$8-IS!{c}9"
        )
        ws_bs[f"{c}6"] = f"={c}4+{c}5"
        ws_bs[f"{c}7"] = f"=Debt!{c}7"
        ws_bs[f"{c}8"] = f"={c}7"
        ws_bs[f"{c}9"] = "=Inputs!$C$15"
        ws_bs[f"{c}10"] = f"=IS!{c}14" if i == 0 else f"={prev}10+IS!{c}14"
        ws_bs[f"{c}11"] = f"={c}9+{c}10"
        ws_bs[f"{c}12"] = f"={c}8+{c}11"
        for r in range(4, 13):
            ws_bs[f"{c}{r}"].number_format = money_fmt

    if inject_v2_bugs:
        # Bug 3: Balance sheet knocked out of balance by -$45,000 in FY2029
        ws_bs["G5"] = "=F5+Inputs!$C$8-IS!G9-45000"

    # 6. Returns (LBO summary)
    ws_ret = wb.create_sheet("Returns")
    ws_ret["B2"] = "Sponsor Returns"
    ws_ret["B2"].font = bold
    ws_ret["C2"] = "Summary"
    ws_ret["C2"].font = bold

    ret_rows = [
        (4, "Entry Enterprise Value", "=IS!C8*Inputs!$C$13", money_fmt),
        (5, "Entry Equity", "=C4-Inputs!$C$18+Inputs!$C$17", money_fmt),
        (6, "Exit Enterprise Value", "=IS!G8*Inputs!$C$14", money_fmt),
        (7, "Exit Equity", "=C6-Debt!G7+BS!G4", money_fmt),
        (8, "MOIC", "=C7/C5", mult_fmt),
        (9, "Equity IRR", "=(C7/C5)^(1/4)-1", pct_fmt),
    ]
    for r, lbl, formula, fmt in ret_rows:
        ws_ret[f"B{r}"] = lbl
        ws_ret[f"C{r}"] = formula
        ws_ret[f"C{r}"].number_format = fmt

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()

    if populate_cache:
        _inject_cached_values(output_path)
    return output_path


if __name__ == "__main__":
    here = Path(__file__).resolve().parent
    v1 = build_operating_model(here / "operating_model_v1.xlsx", inject_v2_bugs=False)
    v2 = build_operating_model(here / "operating_model_v2.xlsx", inject_v2_bugs=True)
    print(f"Generated {v1}")
    print(f"Generated {v2}")
