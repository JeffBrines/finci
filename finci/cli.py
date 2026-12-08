"""Command-line interface for Financial CI (`finci`)."""
from __future__ import annotations

import json
import sys
from pathlib import Path

import click
import yaml
from rich.console import Console
from rich.panel import Panel
from rich.syntax import Syntax
from rich.table import Table

from finci.bindings import resolve_all_bindings, suggest_bindings
from finci.calc import benchmark_recalc_parity, get_recalc_engine
from finci.diff import diff_workbooks
from finci.graph import build_formula_graph, build_structural_summary
from finci.propose import (
    approve_test,
    build_propose_prompt,
    current_approver,
    merge_suites,
    parse_llm_proposal,
    propose_tests,
)
from finci.report import (
    render_diff_html,
    render_diff_terminal,
    render_json,
    render_run_html,
    render_run_terminal,
)
from finci.runner import run_suite
from finci.schema import TestSpec, TestSuite
from finci.workbook import load_model


def _default_suite_path(model_path: Path) -> Path:
    return Path("tests") / f"{model_path.stem}.yaml"


def _discover_suite_for_model(model_path: Path) -> Path | None:
    candidate = _default_suite_path(model_path)
    if candidate.exists():
        return candidate
    tests_dir = Path("tests")
    if tests_dir.is_dir():
        yamls = sorted(tests_dir.glob("*.yaml")) + sorted(tests_dir.glob("*.yml"))
        for y in yamls:
            try:
                s = TestSuite.from_yaml_file(y)
                if s.model and Path(s.model).name == model_path.name:
                    return y
            except Exception:
                continue
        if len(yamls) == 1:
            return yamls[0]
    return None


@click.group()
@click.version_option(package_name="finci")
def main() -> None:
    """Financial CI: deterministic, human-approved tests and semantic diffs for .xlsx models."""


@main.command()
@click.argument("model", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--out", "-o", type=click.Path(path_type=Path), help="Path for scaffolded YAML suite (default: tests/<model>.yaml)")
@click.option("--json", "as_json", is_flag=True, help="Print MNPI-safe structural summary as JSON")
@click.option("--overwrite", is_flag=True, help="Overwrite an existing suite file")
def init(model: Path, out: Path | None, as_json: bool, overwrite: bool) -> None:
    """Inspect a workbook, classify model blocks, build dependency graph, and scaffold bindings."""
    wb = load_model(model)
    graph = build_formula_graph(wb)
    summary = build_structural_summary(wb, graph, include_sample_values=False)
    suggested = suggest_bindings(wb)

    suite_path = out or _default_suite_path(model)
    wrote_suite = False
    if not suite_path.exists() or overwrite:
        suite_path.parent.mkdir(parents=True, exist_ok=True)
        scaffold = TestSuite(
            version=1,
            model=str(model),
            bindings=dict(suggested),
            tests=[],
        )
        suite_path.write_text(scaffold.to_yaml(), encoding="utf-8")
        wrote_suite = True

    if as_json:
        payload = {
            "summary": summary,
            "discovered_bindings": {k: v.model_dump(exclude_none=True) for k, v in suggested.items()},
            "suite_path": str(suite_path),
            "wrote_suite": wrote_suite,
        }
        click.echo(json.dumps(payload, indent=2))
        return

    con = Console()
    con.print(
        Panel(
            f"Workbook: {model}\n"
            f"Sheets:   {len(wb.sheet_names)}  |  Formulas: {wb.formula_cells_total}  |  "
            f"Cache coverage: {wb.cache_coverage:.1%}  |  Cycles: {len(graph.circular_cycles)}",
            title="[bold]Financial CI Init[/bold]",
            border_style="cyan",
        )
    )

    t = Table(title="Detected Model Blocks", show_header=True, expand=True)
    t.add_column("Sheet")
    t.add_column("Block")
    t.add_column("Formulas", justify="right")
    t.add_column("Inputs", justify="right")
    t.add_column("Periods")
    t.add_column("Errors", justify="right")
    for s in summary["sheets"]:
        periods = ", ".join(list(s["period_headers"].values())[:6])
        if len(s["period_headers"]) > 6:
            periods += f" (+{len(s['period_headers']) - 6})"
        t.add_row(
            s["name"],
            s["block"],
            str(s["formula_count"]),
            str(s["numeric_input_count"]),
            periods or "—",
            f"[red]{s['error_count']}[/red]" if s["error_count"] else "0",
        )
    con.print(t)

    if suggested:
        bt = Table(title=f"Auto-Discovered Concept Bindings ({len(suggested)})", show_header=True)
        bt.add_column("Concept")
        bt.add_column("Range")
        bt.add_column("Anchor Label")
        for concept, anchor in suggested.items():
            bt.add_row(concept, anchor.ref or "", f"{anchor.sheet}: {anchor.row_label}")
        con.print(bt)

    if wrote_suite:
        con.print(f"\n[green]Scaffolded suite:[/green] {suite_path}")
    else:
        con.print(f"\n[yellow]Suite already exists (use --overwrite to replace):[/yellow] {suite_path}")
    con.print(f"Next step: [bold]finci propose {model}[/bold] or [bold]finci run {model} --suite {suite_path}[/bold]")


@main.command()
@click.argument("model", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--suite", "-s", type=click.Path(path_type=Path), help="Target YAML test suite path")
@click.option(
    "--provider",
    type=click.Choice(["auto", "curated", "anthropic", "openai", "openai_compat"]),
    default="auto",
    show_default=True,
    help="Proposal generator ('auto' uses configured BYOK API key or falls back to curated financial checks)",
)
@click.option("--llm-model", help="Override LLM model name for the selected provider")
@click.option(
    "--include-sample-values",
    is_flag=True,
    help="Opt-in to send one sample value per row to the LLM (values are stripped by default for confidentiality)",
)
@click.option("--export-prompt", is_flag=True, help="Print MNPI-safe LLM prompt JSON (for external agents) and exit")
@click.option(
    "--from-file",
    type=click.Path(exists=True, dir_okay=False, path_type=Path),
    help="Load AI-drafted candidate JSON/YAML from a file and run the human approval flow",
)
@click.option(
    "--save-draft",
    type=click.Path(path_type=Path),
    help="Save unapproved AI drafts directly to YAML (for PR review) without interactive prompting",
)
@click.option("--accept-all", is_flag=True, help="Accept and stamp all proposed tests non-interactively")
@click.option("--approver", help="Approver identity stamped on accepted tests (defaults to git user.name)")
def propose(
    model: Path,
    suite: Path | None,
    provider: str,
    llm_model: str | None,
    include_sample_values: bool,
    export_prompt: bool,
    from_file: Path | None,
    save_draft: Path | None,
    accept_all: bool,
    approver: str | None,
) -> None:
    """Draft candidate tests from model structure, then accept, edit, or reject each test."""
    suite_path = suite or _default_suite_path(model)
    existing = TestSuite.from_yaml_file(suite_path) if suite_path.exists() else None

    if export_prompt:
        wb = load_model(model)
        prompt = build_propose_prompt(
            wb,
            include_sample_values=include_sample_values,
            existing_suite=existing,
        )
        click.echo(json.dumps(prompt, indent=2))
        return

    con = Console()
    if from_file is not None:
        raw = from_file.read_text(encoding="utf-8")
        try:
            candidate = parse_llm_proposal(raw, model_ref=str(model))
        except Exception:
            # Also support YAML suite draft
            candidate = TestSuite.from_yaml_file(from_file)
            candidate = candidate.model_copy(
                update={
                    "tests": [
                        t.model_copy(update={"origin": "ai_proposed", "approved_by": None, "approved_on": None})
                        for t in candidate.tests
                    ]
                }
            )
        source_used = f"file:{from_file.name}"
    else:
        candidate, source_used = propose_tests(
            model,
            provider=provider,
            llm_model=llm_model,
            include_sample_values=include_sample_values,
            existing_suite=existing,
        )

    if not candidate.tests:
        con.print("[yellow]No candidate tests were proposed for this workbook.[/yellow]")
        return

    if save_draft is not None:
        save_draft.parent.mkdir(parents=True, exist_ok=True)
        save_draft.write_text(candidate.to_yaml(), encoding="utf-8")
        con.print(
            f"[cyan]Saved {len(candidate.tests)} unapproved draft test(s) ({source_used}) to {save_draft}[/cyan]"
        )
        return

    who = approver or current_approver()
    accepted: list[TestSpec] = []

    con.print(
        Panel(
            f"Source:   {source_used}\n"
            f"Model:    {model}\n"
            f"Drafts:   {len(candidate.tests)} candidate test(s)\n"
            f"Approver: {who}",
            title="[bold]Financial CI Proposal Review[/bold]",
            border_style="cyan",
        )
    )

    if accept_all:
        accepted = [approve_test(t, approver=who) for t in candidate.tests]
    else:
        for idx, draft in enumerate(candidate.tests, start=1):
            yaml_snippet = yaml.safe_dump(
                draft.model_dump(by_alias=True, exclude_none=True),
                sort_keys=False,
            )
            con.print(f"\n[bold]Candidate {idx}/{len(candidate.tests)}: {draft.id}[/bold] ({draft.severity})")
            if draft.reason:
                con.print(f"[dim]Reason: {draft.reason}[/dim]")
            con.print(Syntax(yaml_snippet, "yaml", theme="ansi_dark"))

            while True:
                choice = click.prompt(
                    "Decision [a=accept, e=edit, r=reject, q=quit]",
                    type=click.Choice(["a", "e", "r", "q"], case_sensitive=False),
                    default="a",
                ).lower()
                if choice == "a":
                    accepted.append(approve_test(draft, approver=who))
                    con.print(f"[green]Accepted {draft.id}[/green]")
                    break
                if choice == "e":
                    edited = click.edit(yaml_snippet, extension=".yaml")
                    if edited is None:
                        con.print("[yellow]Edit cancelled; keeping original draft.[/yellow]")
                        continue
                    try:
                        parsed = yaml.safe_load(edited)
                        draft = TestSpec.model_validate(parsed)
                        yaml_snippet = yaml.safe_dump(
                            draft.model_dump(by_alias=True, exclude_none=True),
                            sort_keys=False,
                        )
                        con.print("[cyan]Updated draft:[/cyan]")
                        con.print(Syntax(yaml_snippet, "yaml", theme="ansi_dark"))
                    except Exception as exc:
                        con.print(f"[red]Invalid test YAML: {exc}[/red]")
                        continue
                if choice == "r":
                    con.print(f"[dim]Rejected {draft.id}[/dim]")
                    break
                if choice == "q":
                    break
            if choice == "q":
                break

    if not accepted:
        con.print("\n[yellow]No tests accepted; suite unchanged.[/yellow]")
        return

    incoming = TestSuite(
        version=1,
        model=str(model),
        tests=accepted,
        bindings=candidate.bindings,
    )
    final_suite = merge_suites(existing, incoming)
    suite_path.parent.mkdir(parents=True, exist_ok=True)
    suite_path.write_text(final_suite.to_yaml(), encoding="utf-8")
    con.print(
        f"\n[bold green]Saved {len(accepted)} approved test(s) to {suite_path}[/bold green] "
        f"(total tests in suite: {len(final_suite.tests)})"
    )
    con.print(f"Run now: [bold]finci run {model} --suite {suite_path}[/bold]")


@main.command()
@click.argument("model", required=False, type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--suite", "-s", type=click.Path(exists=True, dir_okay=False, path_type=Path), help="Path to YAML test suite")
@click.option(
    "--engine",
    type=click.Choice(["auto", "cached", "formulas", "libreoffice"]),
    default="auto",
    show_default=True,
    help="Evaluation backend ('auto' uses cached Excel values for static checks and recalc for scenarios/sensitivities)",
)
@click.option("--recalc", is_flag=True, help="Force independent recalculation of all baseline checks")
@click.option("--no-builtin", is_flag=True, help="Disable built-in structural checks")
@click.option("--include-unapproved", is_flag=True, help="Execute unapproved ai_proposed tests (dry run)")
@click.option(
    "--format",
    "fmt",
    type=click.Choice(["terminal", "json", "html"]),
    default="terminal",
    show_default=True,
    help="Stdout output format",
)
@click.option("--html-out", type=click.Path(path_type=Path), help="Write self-contained HTML report to file")
@click.option("--json-out", type=click.Path(path_type=Path), help="Write JSON report to file")
def run(
    model: Path | None,
    suite: Path | None,
    engine: str,
    recalc: bool,
    no_builtin: bool,
    include_unapproved: bool,
    fmt: str,
    html_out: Path | None,
    json_out: Path | None,
) -> None:
    """Run deterministic financial tests against a workbook and output verdicts."""
    suite_obj: TestSuite | None = None
    suite_path = suite

    if suite_path is not None:
        suite_obj = TestSuite.from_yaml_file(suite_path)
        if model is None:
            if not suite_obj.model:
                raise click.UsageError("Provide MODEL argument or set 'model:' in the suite YAML.")
            candidate_model = Path(suite_obj.model)
            if not candidate_model.exists():
                rel = (suite_path.parent / candidate_model).resolve()
                if rel.exists():
                    candidate_model = rel
            if not candidate_model.exists():
                raise click.UsageError(f"Model path from suite not found: {suite_obj.model}")
            model = candidate_model
    else:
        if model is None:
            raise click.UsageError("Provide a MODEL (.xlsx) path and/or --suite <file.yaml>.")
        discovered = _discover_suite_for_model(model)
        if discovered is not None:
            suite_path = discovered
            suite_obj = TestSuite.from_yaml_file(discovered)

    assert model is not None
    report = run_suite(
        model,
        suite_obj,
        suite_path=suite_path,
        engine=engine,
        force_recalc=recalc,
        include_unapproved=include_unapproved,
        include_builtin_structural=False if no_builtin else None,
    )

    if html_out is not None:
        html_out.parent.mkdir(parents=True, exist_ok=True)
        html_out.write_text(render_run_html(report), encoding="utf-8")
    if json_out is not None:
        json_out.parent.mkdir(parents=True, exist_ok=True)
        json_out.write_text(render_json(report), encoding="utf-8")

    if fmt == "json":
        click.echo(render_json(report))
    elif fmt == "html":
        click.echo(render_run_html(report))
    else:
        render_run_terminal(report)

    sys.exit(0 if report.passed else 1)


@main.command()
@click.argument("old_model", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.argument("new_model", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--suite", "-s", type=click.Path(exists=True, dir_okay=False, path_type=Path), help="Suite to rerun on NEW_MODEL")
@click.option(
    "--engine",
    type=click.Choice(["auto", "cached", "formulas", "libreoffice"]),
    default="auto",
    show_default=True,
)
@click.option("--recalc", is_flag=True, help="Force independent recalculation when rerunning suite")
@click.option(
    "--format",
    "fmt",
    type=click.Choice(["terminal", "json", "html"]),
    default="terminal",
    show_default=True,
)
@click.option("--html-out", type=click.Path(path_type=Path), help="Write self-contained HTML diff report")
@click.option("--json-out", type=click.Path(path_type=Path), help="Write JSON diff report")
@click.option(
    "--fail-on-critical-diff",
    is_flag=True,
    help="Exit non-zero if a critical logic change (e.g. formula overwritten with hardcode or error introduced) is detected",
)
def diff(
    old_model: Path,
    new_model: Path,
    suite: Path | None,
    engine: str,
    recalc: bool,
    fmt: str,
    html_out: Path | None,
    json_out: Path | None,
    fail_on_critical_diff: bool,
) -> None:
    """Compare two workbook versions for logic changes, rewired references, and new hardcodes."""
    suite_obj = TestSuite.from_yaml_file(suite) if suite else None
    report = diff_workbooks(
        old_model,
        new_model,
        suite=suite_obj,
        suite_path=suite,
        engine=engine,
        force_recalc=recalc,
    )

    if html_out is not None:
        html_out.parent.mkdir(parents=True, exist_ok=True)
        html_out.write_text(render_diff_html(report), encoding="utf-8")
    if json_out is not None:
        json_out.parent.mkdir(parents=True, exist_ok=True)
        json_out.write_text(render_json(report), encoding="utf-8")

    if fmt == "json":
        click.echo(render_json(report))
    elif fmt == "html":
        click.echo(render_diff_html(report))
    else:
        render_diff_terminal(report)

    failed = False
    if report.suite_run is not None and not report.suite_run.passed:
        failed = True
    if fail_on_critical_diff and any(c.severity == "critical" for c in report.logic_changes):
        failed = True
    sys.exit(1 if failed else 0)


@main.command()
@click.argument("model", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option(
    "--engine",
    type=click.Choice(["auto", "formulas", "libreoffice"]),
    default="auto",
    show_default=True,
)
@click.option("--json", "as_json", is_flag=True, help="Output parity report as JSON")
def benchmark(model: Path, engine: str, as_json: bool) -> None:
    """Benchmark recalculation engine parity against Excel's saved cached values."""
    wb = load_model(model)
    graph = build_formula_graph(wb)
    recalc_eng = get_recalc_engine(engine)
    if recalc_eng is None:
        raise click.ClickException(
            f"Recalculation engine '{engine}' is not available. Install `finci[recalc]` or LibreOffice."
        )
    parity = benchmark_recalc_parity(wb, graph, recalc_eng)
    if as_json:
        click.echo(json.dumps(parity.__dict__, indent=2))
        return

    con = Console()
    style = "green" if parity.parity_pct >= 99.0 else "yellow"
    con.print(
        Panel(
            f"Engine:         {parity.engine_name}\n"
            f"Formula cells:  {parity.total_formula_cells}\n"
            f"Compared:       {parity.compared_cells} (missing cache: {parity.missing_cache_cells})\n"
            f"Matched:        {parity.matched_cells} ({parity.parity_pct:.2f}% parity)\n"
            f"Mismatched:     {parity.mismatched_cells}  |  Unevaluated: {parity.unevaluated_cells}\n"
            f"Unsupported fn: {', '.join(parity.unsupported_functions) or 'none'}",
            title="[bold]Recalculation Parity Benchmark[/bold]",
            border_style=style,
        )
    )
    if parity.mismatches:
        t = Table(title="Sample Mismatches (up to 15)")
        t.add_column("Cell")
        t.add_column("Formula")
        t.add_column("Saved")
        t.add_column("Recalc")
        t.add_column("Reason")
        for m in parity.mismatches[:15]:
            t.add_row(
                str(m["cell"]),
                str(m.get("formula", "")),
                str(m.get("saved", "")),
                str(m.get("recalculated", "")),
                str(m.get("reason", "")),
            )
        con.print(t)


@main.command("validate-suite")
@click.argument("suite", type=click.Path(exists=True, dir_okay=False, path_type=Path))
@click.option("--model", "-m", type=click.Path(exists=True, dir_okay=False, path_type=Path), help="Verify bindings against this workbook")
def validate_suite_cmd(suite: Path, model: Path | None) -> None:
    """Validate a YAML test suite schema, approval provenance, and optional workbook bindings."""
    con = Console()
    try:
        s = TestSuite.from_yaml_file(suite)
    except Exception as exc:
        con.print(f"[red]Invalid suite YAML:[/red] {exc}")
        sys.exit(1)

    approved = sum(1 for t in s.tests if t.is_approved)
    pending = len(s.tests) - approved
    con.print(
        f"[green]Valid schema:[/green] {suite} — {len(s.tests)} test(s) "
        f"({approved} approved, {pending} awaiting approval), {len(s.bindings)} binding(s)"
    )

    if model is not None:
        wb = load_model(model)
        resolved, drifts, errors = resolve_all_bindings(wb, s.bindings)
        for d in drifts:
            con.print(
                f"[yellow]Drift:[/yellow] '{d.concept}' moved from {d.stored_ref} -> {d.resolved_ref}"
            )
        for err in errors:
            con.print(f"[red]Binding error:[/red] {err}")
        if errors:
            sys.exit(1)
        con.print(f"[green]All {len(resolved)} binding(s) resolved cleanly against {model}[/green]")


if __name__ == "__main__":
    main()
