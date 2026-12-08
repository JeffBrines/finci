# finci — Financial CI

**`pytest` for financial models, with an AI that drafts the first set of tests.**

`finci` runs a library of executable, human-approved tests against every version of an `.xlsx` financial model, flags broken numbers and logic changes at the exact cell before anyone acts on them, and versions tests as plain YAML alongside your models.

> **Core thesis:** The AI should not grade the math. It reads model structure, proposes deterministic assertions, and a human approves, edits, or rejects them. A calculation engine runs the approved suite on every change — regardless of whether an analyst, Copilot, Claude, or an in-house agent built the workbook.

## Why Financial CI?

- **Deterministic verdicts:** Every pass/fail decision comes from computed numbers, never LLM opinion.
- **AI proposes, humans approve:** Unapproved `ai_proposed` tests are skipped by default until explicitly stamped with `approved_by` and `approved_on`.
- **Concept-to-cell bindings:** Tests assert against named financial concepts (`total_assets`, `equity_irr`), mapped separately to cells or semantic row-label anchors so suites survive layout edits and port across models.
- **Producer-agnostic:** Runs on any `.xlsx` workbook from Excel, Google Sheets export, Claude, ChatGPT, or Python model builders.
- **Point at the cell:** Failures report exact `Sheet!Cell`, period header, expected vs. actual values, formula, and dollar impact.
- **Quiet by default:** Modeling-aware structural checks (e.g., historical actual columns left of projection formulas are not flagged as hardcodes), explicit tolerances, and ignore lists.
- **Local-first & MNPI-safe:** Runs 100% locally. `finci propose` strips all numeric values by default and sends only workbook structure unless you explicitly opt in.

## Quick start

```bash
pip install -e ".[dev]"

# 1. Inspect a workbook, classify blocks, and scaffold concept bindings
finci init examples/operating_model_v1.xlsx

# 2. Draft candidate tests (uses BYOK ANTHROPIC_API_KEY / OPENAI_API_KEY, or curated offline templates)
#    and accept, edit, or reject each test in the terminal
finci propose examples/operating_model_v1.xlsx --provider curated

# 3. Run the approved suite (terminal + self-contained HTML + JSON)
finci run examples/operating_model_v1.xlsx \
  --suite examples/tests/operating_model.yaml \
  --html-out report.html \
  --json-out report.json

# 4. Semantic diff between v1 and v2 + rerun the suite on v2
finci diff examples/operating_model_v1.xlsx examples/operating_model_v2.xlsx \
  --suite examples/tests/operating_model.yaml \
  --html-out diff-report.html
```

## Test model (YAML)

Tests live as plain-text YAML in `tests/` and diff, review, and version like code:

```yaml
version: 1
model: operating_model_v1.xlsx

tests:
  - id: bs-balances
    title: Balance sheet balances in every period
    kind: identity
    assert: total_assets == total_liabilities + total_equity
    for_each: period
    tolerance: 1.00
    severity: critical
    origin: ai_proposed
    approved_by: jbrines
    approved_on: 2026-12-08

  - id: growth-down-irr-down
    title: Lower revenue growth never raises equity IRR
    kind: sensitivity
    vary: { input: revenue_growth, from: 0.08, to: 0.03 }
    expect: { output: equity_irr, direction: down }
    severity: critical
    origin: ai_proposed
    approved_by: jbrines
    approved_on: 2026-12-08

bindings:
  total_assets:
    ref: "BS!C6:G6"
    sheet: BS
    row_label: Total Assets
    cols: "C:G"
  total_liabilities: "BS!C8:G8"
  total_equity: "BS!C11:G11"
  revenue_growth: "Inputs!C4"
  equity_irr: "Returns!C9"
```

### Supported test kinds

| Kind | What it verifies |
| --- | --- |
| `identity` | Accounting equation holds across periods within tolerance (`total_assets == total_liabilities + total_equity`) |
| `tie_out` | Cross-sheet agreement (`cf_ending_cash == bs_cash`) |
| `source_reconciliation` | Model cell(s) reconcile to audited actuals or external figures |
| `bounds` | Value or ratio stays within range (`net_leverage <= 6.0`, `0 <= gross_profit / revenue <= 1`) |
| `sensitivity` | Directional or magnitude response when an input is perturbed (via pluggable recalculation engine) |
| `scenario` | Assertions hold under simultaneous input overrides (`covenant_headroom > 0` at 3% growth) |
| `structural` | Graph-level hygiene: Excel errors (`#REF!`, `#DIV/0!`), hardcodes inside formula rows, embedded magic numbers, broken R1C1 row-formula patterns, circular references |
| `regression` | Outputs stay unchanged vs. a baseline workbook unless explicitly listed inputs changed |

## Calculation engine architecture

`finci` separates **Tier 1 (as-saved)** checks from **Tier 2 (recalculation)** checks behind a swappable `CalcEngine` interface:

- **Tier 1 (`cached`)**: Reads Excel's saved cached values (`openpyxl data_only=True`) for static tests (`identity`, `tie_out`, `source_reconciliation`, `bounds`, `regression`). Zero evaluator drift, 100% Excel fidelity. If a workbook was generated by `openpyxl` / an AI script without cached values, `finci` warns and automatically falls back to recalculation when available.
- **Tier 2 (`formulas` / `libreoffice`)**: Independently recalculates workbooks for `sensitivity`, `scenario`, or `--recalc` runs. Before recalculating, `finci` inspects the output cell's exact dependency cone and marks tests relying on unsupported Excel functions (`OFFSET`, `INDIRECT`, `LET`, `LAMBDA`, etc.) as `UNSUPPORTED` rather than guessing.

Benchmark recalculation parity on any workbook:

```bash
finci benchmark examples/operating_model_v1.xlsx
```

## AI proposal & coding-agent workflows

`finci propose` is provider-agnostic and MNPI-safe by default (`values_stripped: true`):

- **Curated offline starter:** `finci propose model.xlsx --provider curated`
- **BYOK Anthropic / OpenAI / OpenAI-compatible:** set `ANTHROPIC_API_KEY`, `OPENAI_API_KEY`, or `FINCI_LLM_BASE_URL`
- **External coding agents (Claude Code / Codex):**
  ```bash
  finci propose model.xlsx --export-prompt > prompt.json
  # Agent drafts candidate JSON -> human approves interactively:
  finci propose model.xlsx --from-file candidate.json
  ```

## CI & Pre-commit integration

### GitHub Actions

```yaml
- uses: JeffBrines/finci@main
  with:
    model: models/operating_model.xlsx
    suite: tests/operating_model.yaml
    previous-model: models/operating_model_prev.xlsx
```

### Pre-commit hook

```yaml
repos:
  - repo: https://github.com/JeffBrines/finci
    rev: main
    hooks:
      - id: finci-run
```

## Development

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -e ".[dev]"
pytest -q
```

## License

MIT. See [`LICENSE`](LICENSE).
