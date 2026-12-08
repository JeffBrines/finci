"""Terminal (Rich), self-contained HTML, and JSON report renderers for runs and semantic diffs."""
from __future__ import annotations

import html
from pathlib import Path

from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich.text import Text

from finci.schema import DiffReport, RunReport, TestResult
from finci.workbook import canonical_ref

_STATUS_STYLE = {
    "pass": "bold green",
    "fail": "bold red",
    "skipped": "yellow",
    "unsupported": "magenta",
    "error": "bold red",
}

_SEVERITY_STYLE = {
    "critical": "bold red",
    "high": "red",
    "medium": "yellow",
    "low": "cyan",
}


def render_run_terminal(report: RunReport, *, console: Console | None = None) -> None:
    """Render a crisp, high-signal Financial CI verdict to the terminal."""
    con = console or Console()
    verdict = Text("PASS", style="bold green") if report.passed else Text("FAIL", style="bold red")
    header = Text.assemble(
        ("Financial CI  ", "bold white"),
        verdict,
        (f"   {report.passed_count}/{report.total} passed", "white"),
        (f"  |  {report.failed_count} failed", "red" if report.failed_count else "dim"),
        (f"  |  {report.skipped_count} skipped", "yellow" if report.skipped_count else "dim"),
        (
            f"  |  {report.unsupported_count} unsupported",
            "magenta" if report.unsupported_count else "dim",
        ),
    )
    meta_lines = [
        f"Model:   {report.model_path}",
        f"Engine:  {report.engine} (recalc={'yes' if report.recalc_available else 'no'})",
    ]
    if report.suite_path:
        meta_lines.append(f"Suite:   {report.suite_path}")
    if report.max_dollar_impact is not None:
        meta_lines.append(f"Max Dollar Impact: ${report.max_dollar_impact:,.2f}")
    if report.unapproved_skipped_count:
        meta_lines.append(
            f"Pending Approval:  {report.unapproved_skipped_count} AI-proposed test(s) skipped until approved"
        )

    con.print(Panel("\n".join(meta_lines), title=header, border_style="green" if report.passed else "red"))

    if report.warnings:
        for w in report.warnings:
            con.print(f"[yellow]! Warning:[/yellow] {w}")

    table = Table(show_header=True, header_style="bold", expand=True)
    table.add_column("Status", width=11)
    table.add_column("Severity", width=9)
    table.add_column("Test", ratio=2)
    table.add_column("Kind", width=14)
    table.add_column("Details", ratio=3)

    for res in report.results:
        status_txt = Text(res.status.upper(), style=_STATUS_STYLE.get(res.status, "white"))
        sev_txt = Text(res.severity, style=_SEVERITY_STYLE.get(res.severity, "white"))
        detail = res.summary
        if res.approved_by:
            detail += f"  [dim](approved: {res.approved_by})[/dim]"
        table.add_row(status_txt, sev_txt, f"[bold]{res.id}[/bold]\n[dim]{res.title}[/dim]", res.kind, detail)

    con.print(table)

    # Point directly at failing cells
    failed_tests = [r for r in report.results if r.status in {"fail", "error", "unsupported"} and r.failures]
    if failed_tests:
        con.print("\n[bold red]Cell-level failures[/bold red]")
        for res in failed_tests:
            con.print(f"  [bold]{res.id}[/bold] — {res.title}")
            for f in res.failures[:12]:
                loc = canonical_ref(f.sheet, f.cell)
                period = f" ({f.period})" if f.period else ""
                impact = f"  [bold red]${f.dollar_impact:,.2f} impact[/bold red]" if f.dollar_impact else ""
                con.print(f"    • [cyan]{loc}{period}[/cyan]: {f.message}{impact}")
                if f.formula:
                    con.print(f"      [dim]Formula: {f.formula}[/dim]")
            if len(res.failures) > 12:
                con.print(f"    [dim]... and {len(res.failures) - 12} more failure(s)[/dim]")


def render_diff_terminal(diff: DiffReport, *, console: Console | None = None) -> None:
    """Render semantic workbook diff to the terminal."""
    con = console or Console()
    header = Text.assemble(
        ("Financial CI Diff  ", "bold white"),
        (f"{len(diff.logic_changes)} logic change(s)", "red" if diff.logic_changes else "green"),
        (f"  |  {len(diff.input_changes)} input change(s)", "yellow" if diff.input_changes else "dim"),
        (f"  |  {diff.value_changes_count} value delta(s)", "cyan"),
    )
    lines = [
        f"Old: {diff.old_model}",
        f"New: {diff.new_model}",
    ]
    if diff.sheets_added:
        lines.append(f"Sheets added:   {', '.join(diff.sheets_added)}")
    if diff.sheets_removed:
        lines.append(f"Sheets removed: {', '.join(diff.sheets_removed)}")
    con.print(Panel("\n".join(lines), title=header, border_style="cyan"))

    if diff.logic_changes:
        t = Table(title="Logic & Formula Changes", show_header=True, expand=True)
        t.add_column("Severity", width=9)
        t.add_column("Cell", width=18)
        t.add_column("Line Item", ratio=1)
        t.add_column("Type", width=20)
        t.add_column("Change", ratio=3)
        for ch in diff.logic_changes[:40]:
            loc = canonical_ref(ch.sheet, ch.cell)
            if ch.period:
                loc += f" ({ch.period})"
            sev = Text(ch.severity, style=_SEVERITY_STYLE.get(ch.severity, "white"))
            desc = ch.detail
            if ch.delta is not None:
                desc += f" [delta {ch.delta:+,.2f}]"
            t.add_row(sev, loc, ch.row_label or "", ch.change_type, desc)
        con.print(t)

    if diff.input_changes:
        t_in = Table(title="Input Assumption Changes", show_header=True, expand=True)
        t_in.add_column("Cell", width=18)
        t_in.add_column("Line Item", ratio=1)
        t_in.add_column("Old", justify="right")
        t_in.add_column("New", justify="right")
        t_in.add_column("Delta", justify="right")
        for ch in diff.input_changes[:25]:
            t_in.add_row(
                canonical_ref(ch.sheet, ch.cell),
                ch.row_label or "",
                str(ch.old_value),
                str(ch.new_value),
                f"{ch.delta:+,.4g}" if ch.delta is not None else "",
            )
        con.print(t_in)

    if diff.suite_run is not None:
        con.print()
        render_run_terminal(diff.suite_run, console=con)


def _esc(val: object) -> str:
    return html.escape("" if val is None else str(val))


def _render_result_rows_html(results: list[TestResult]) -> str:
    rows: list[str] = []
    for res in results:
        badge_cls = f"badge badge-{res.status}"
        sev_cls = f"sev sev-{res.severity}"
        prov = ""
        if res.approved_by:
            prov = f"<div class='meta'>Approved by {_esc(res.approved_by)} on {_esc(res.approved_on or '')}</div>"
        elif res.origin == "builtin":
            prov = "<div class='meta'>Built-in structural check</div>"
        elif res.origin == "ai_proposed":
            prov = "<div class='meta'>AI-proposed (unapproved)</div>"

        failures_html = ""
        if res.failures:
            items = []
            for f in res.failures[:25]:
                loc = canonical_ref(f.sheet, f.cell)
                period = f" ({_esc(f.period)})" if f.period else ""
                impact = (
                    f"<span class='impact'>${f.dollar_impact:,.2f} impact</span>"
                    if f.dollar_impact is not None
                    else ""
                )
                formula_line = f"<div class='formula'>Formula: <code>{_esc(f.formula)}</code></div>" if f.formula else ""
                items.append(
                    f"<li><strong>{_esc(loc)}{period}</strong> {impact}"
                    f"<div class='fail-msg'>{_esc(f.message)}</div>{formula_line}</li>"
                )
            extra = (
                f"<li class='meta'>...and {len(res.failures) - 25} more</li>"
                if len(res.failures) > 25
                else ""
            )
            failures_html = f"<ul class='fail-list'>{''.join(items)}{extra}</ul>"

        rows.append(
            f"<tr>"
            f"<td><span class='{badge_cls}'>{_esc(res.status.upper())}</span></td>"
            f"<td><span class='{sev_cls}'>{_esc(res.severity)}</span></td>"
            f"<td><strong>{_esc(res.id)}</strong><div class='title'>{_esc(res.title)}</div>{prov}</td>"
            f"<td><code>{_esc(res.kind)}</code></td>"
            f"<td><div>{_esc(res.summary)}</div>{failures_html}</td>"
            f"</tr>"
        )
    return "\n".join(rows)


def render_run_html(report: RunReport, *, diff: DiffReport | None = None) -> str:
    """Render a self-contained, offline-safe HTML Financial CI report."""
    verdict_label = "PASS" if report.passed else "FAIL"
    verdict_cls = "pass" if report.passed else "fail"
    impact_str = f"${report.max_dollar_impact:,.2f}" if report.max_dollar_impact is not None else "—"

    warnings_html = ""
    if report.warnings:
        w_items = "".join(f"<li>{_esc(w)}</li>" for w in report.warnings)
        warnings_html = f"<div class='callout warn'><strong>Notices &amp; Drift</strong><ul>{w_items}</ul></div>"

    diff_html = ""
    if diff is not None:
        logic_rows = "".join(
            f"<tr>"
            f"<td><span class='sev sev-{_esc(c.severity)}'>{_esc(c.severity)}</span></td>"
            f"<td><code>{_esc(canonical_ref(c.sheet, c.cell))}</code>"
            f"{(' (' + _esc(c.period) + ')') if c.period else ''}</td>"
            f"<td>{_esc(c.row_label or '')}</td>"
            f"<td><code>{_esc(c.change_type)}</code></td>"
            f"<td>{_esc(c.detail)}</td>"
            f"</tr>"
            for c in diff.logic_changes
        )
        diff_html = f"""
        <section class="card">
          <h2>Semantic Diff ({_esc(Path(diff.old_model).name)} → {_esc(Path(diff.new_model).name)})</h2>
          <p class="meta">{len(diff.logic_changes)} logic change(s) · {len(diff.input_changes)} input change(s) · {diff.value_changes_count} value delta(s)</p>
          {'<p>No formula or logic changes detected.</p>' if not diff.logic_changes else f'''
          <table>
            <thead><tr><th>Severity</th><th>Cell</th><th>Line Item</th><th>Type</th><th>Detail</th></tr></thead>
            <tbody>{logic_rows}</tbody>
          </table>'''}
        </section>
        """

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>Financial CI Report — {_esc(Path(report.model_path).name)}</title>
<style>
  :root {{
    --bg: #f8fafc; --card: #ffffff; --text: #0f172a; --muted: #64748b; --border: #e2e8f0;
    --pass: #15803d; --pass-bg: #dcfce7; --fail: #b91c1c; --fail-bg: #fee2e2;
    --warn: #a16207; --warn-bg: #fef9c3; --unsup: #7e22ce; --unsup-bg: #f3e8ff;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
         background: var(--bg); color: var(--text); line-height: 1.5; padding: 32px 24px; }}
  .wrap {{ max-width: 1120px; margin: 0 auto; }}
  header {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 16px; margin-bottom: 24px; }}
  h1 {{ margin: 0; font-size: 22px; }}
  h2 {{ margin: 0 0 12px 0; font-size: 16px; }}
  .verdict {{ padding: 6px 14px; border-radius: 999px; font-weight: 700; font-size: 14px; letter-spacing: .04em; }}
  .verdict.pass {{ background: var(--pass-bg); color: var(--pass); }}
  .verdict.fail {{ background: var(--fail-bg); color: var(--fail); }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; margin-bottom: 20px; }}
  .kpi {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px 16px; }}
  .kpi .lbl {{ font-size: 12px; color: var(--muted); text-transform: uppercase; letter-spacing: .04em; }}
  .kpi .val {{ font-size: 24px; font-weight: 700; margin-top: 4px; }}
  .card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 20px; margin-bottom: 20px; overflow-x: auto; }}
  .callout {{ border-radius: 8px; padding: 12px 16px; margin-bottom: 20px; font-size: 14px; }}
  .callout.warn {{ background: var(--warn-bg); color: var(--warn); border: 1px solid #fde047; }}
  .callout ul {{ margin: 6px 0 0 18px; padding: 0; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
  th, td {{ text-align: left; padding: 10px 12px; border-bottom: 1px solid var(--border); vertical-align: top; }}
  th {{ font-size: 12px; text-transform: uppercase; letter-spacing: .04em; color: var(--muted); background: #f1f5f9; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; }}
  .badge-pass {{ background: var(--pass-bg); color: var(--pass); }}
  .badge-fail, .badge-error {{ background: var(--fail-bg); color: var(--fail); }}
  .badge-skipped {{ background: var(--warn-bg); color: var(--warn); }}
  .badge-unsupported {{ background: var(--unsup-bg); color: var(--unsup); }}
  .sev {{ font-size: 12px; font-weight: 600; }}
  .sev-critical {{ color: var(--fail); }}
  .sev-high {{ color: #c2410c; }}
  .sev-medium {{ color: var(--warn); }}
  .sev-low {{ color: var(--muted); }}
  .title {{ color: var(--text); font-size: 13px; }}
  .meta {{ color: var(--muted); font-size: 12px; }}
  .fail-list {{ margin: 8px 0 0 0; padding-left: 18px; }}
  .fail-list li {{ margin-bottom: 6px; }}
  .fail-msg {{ font-size: 13px; }}
  .formula {{ font-size: 12px; color: var(--muted); }}
  .impact {{ display: inline-block; margin-left: 6px; padding: 1px 6px; border-radius: 4px; background: var(--fail-bg); color: var(--fail); font-size: 11px; font-weight: 600; }}
  code {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 12px; background: #f1f5f9; padding: 1px 4px; border-radius: 4px; }}
  footer {{ text-align: center; font-size: 12px; color: var(--muted); margin-top: 24px; }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div>
      <h1>Financial CI Verification Report</h1>
      <div class="meta">Model: <code>{_esc(report.model_path)}</code> · Engine: <code>{_esc(report.engine)}</code> · Ran at {_esc(report.ran_at)}</div>
    </div>
    <span class="verdict {verdict_cls}">{verdict_label}</span>
  </header>

  <section class="kpis">
    <div class="kpi"><div class="lbl">Passed</div><div class="val" style="color:var(--pass)">{report.passed_count} / {report.total}</div></div>
    <div class="kpi"><div class="lbl">Failed</div><div class="val" style="color:{'var(--fail)' if report.failed_count else 'var(--text)'}">{report.failed_count}</div></div>
    <div class="kpi"><div class="lbl">Skipped / Unsup.</div><div class="val">{report.skipped_count} / {report.unsupported_count}</div></div>
    <div class="kpi"><div class="lbl">Max Dollar Impact</div><div class="val">{impact_str}</div></div>
  </section>

  {warnings_html}
  {diff_html}

  <section class="card">
    <h2>Test Verdicts</h2>
    <table>
      <thead>
        <tr><th style="width:96px">Status</th><th style="width:84px">Severity</th><th>Test</th><th style="width:130px">Kind</th><th>Result &amp; Cell Details</th></tr>
      </thead>
      <tbody>
        {_render_result_rows_html(report.results)}
      </tbody>
    </table>
  </section>

  <footer>Generated by <strong>finci</strong> · Deterministic verdicts from computed numbers · AI proposes, humans approve</footer>
</div>
</body>
</html>
"""


def render_diff_html(diff: DiffReport) -> str:
    """Render standalone HTML for a diff (including suite rerun if present)."""
    if diff.suite_run is not None:
        return render_run_html(diff.suite_run, diff=diff)
    placeholder_run = RunReport(
        model_path=diff.new_model,
        ran_at=diff.compared_at,
        engine="diff",
        passed=len([c for c in diff.logic_changes if c.severity == "critical"]) == 0,
        total=0,
        passed_count=0,
        failed_count=0,
        skipped_count=0,
        unsupported_count=0,
        error_count=0,
    )
    return render_run_html(placeholder_run, diff=diff)


def render_json(model: RunReport | DiffReport) -> str:
    """Serialize a RunReport or DiffReport to clean JSON."""
    return model.model_dump_json(indent=2)
