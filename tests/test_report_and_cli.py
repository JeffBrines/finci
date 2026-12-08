"""Tests for HTML/JSON/terminal report renderers and end-to-end CLI workflows."""
from __future__ import annotations

import json
from pathlib import Path

from click.testing import CliRunner

from finci.cli import main


def test_cli_init_and_validate_suite(v1_model: Path, tmp_path: Path) -> None:
    runner = CliRunner()
    out_yaml = tmp_path / "tests" / "model.yaml"
    res = runner.invoke(main, ["init", str(v1_model), "--out", str(out_yaml), "--json"])
    assert res.exit_code == 0, res.output
    payload = json.loads(res.output)
    assert payload["wrote_suite"] is True
    assert "total_assets" in payload["discovered_bindings"]
    assert out_yaml.exists()

    val = runner.invoke(main, ["validate-suite", str(out_yaml), "--model", str(v1_model)])
    assert val.exit_code == 0, val.output


def test_cli_propose_interactive_and_run_e2e(v1_model: Path, tmp_path: Path) -> None:
    runner = CliRunner()
    suite_file = tmp_path / "tests" / "approved.yaml"

    # Accept first two curated candidates, reject third, quit
    res = runner.invoke(
        main,
        ["propose", str(v1_model), "--provider", "curated", "--suite", str(suite_file), "--approver", "jbrines"],
        input="a\na\nr\nq\n",
    )
    assert res.exit_code == 0, res.output
    assert suite_file.exists()
    content = suite_file.read_text(encoding="utf-8")
    assert "approved_by: jbrines" in content

    html_out = tmp_path / "report.html"
    json_out = tmp_path / "report.json"
    run_res = runner.invoke(
        main,
        [
            "run",
            str(v1_model),
            "--suite",
            str(suite_file),
            "--format",
            "json",
            "--html-out",
            str(html_out),
            "--json-out",
            str(json_out),
        ],
    )
    assert run_res.exit_code == 0, run_res.output
    parsed = json.loads(run_res.output)
    assert parsed["passed"] is True
    assert html_out.exists()
    assert "Financial CI Verification Report" in html_out.read_text(encoding="utf-8")
    assert json_out.exists()


def test_cli_diff_exits_nonzero_when_v2_fails_suite(
    v1_model: Path, v2_model: Path, example_suite_path: Path, tmp_path: Path
) -> None:
    runner = CliRunner()
    html_out = tmp_path / "diff.html"
    res = runner.invoke(
        main,
        [
            "diff",
            str(v1_model),
            str(v2_model),
            "--suite",
            str(example_suite_path),
            "--format",
            "json",
            "--html-out",
            str(html_out),
        ],
    )
    assert res.exit_code == 1
    data = json.loads(res.output)
    assert len(data["logic_changes"]) >= 3
    assert data["suite_run"]["passed"] is False
    assert html_out.exists()
    assert "Semantic Diff" in html_out.read_text(encoding="utf-8")


def test_cli_export_prompt_and_benchmark(v1_model: Path) -> None:
    runner = CliRunner()
    p_res = runner.invoke(main, ["propose", str(v1_model), "--export-prompt"])
    assert p_res.exit_code == 0, p_res.output
    prompt = json.loads(p_res.output)
    assert prompt["values_stripped"] is True
    assert "structural_summary" in prompt["user"]

    b_res = runner.invoke(main, ["benchmark", str(v1_model), "--json"])
    assert b_res.exit_code == 0, b_res.output
    bench = json.loads(b_res.output)
    assert bench["parity_pct"] == 100.0
