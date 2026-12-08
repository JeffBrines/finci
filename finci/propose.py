"""Provider-agnostic AI test proposer, curated standard library, and human-approval helpers.

Product principle: the LLM NEVER casts the deciding vote. It reads an MNPI-safe structural
summary of the workbook (values stripped by default), proposes candidate YAML assertions
with one-line reasons, and every accepted test is explicitly approved by a human before
entering the active suite.
"""
from __future__ import annotations

import getpass
import json
import os
import re
import subprocess
import urllib.error
import urllib.request
from datetime import date
from pathlib import Path
from typing import Any

from finci.bindings import suggest_bindings
from finci.graph import build_formula_graph, build_structural_summary
from finci.schema import BindingAnchor, BindingValue, TestSpec, TestSuite
from finci.workbook import WorkbookModel, load_model


def current_approver() -> str:
    """Detect a reasonable default approver identity from git config or OS user."""
    try:
        out = subprocess.check_output(
            ["git", "config", "user.name"],
            stderr=subprocess.DEVNULL,
            text=True,
            timeout=2,
        ).strip()
        if out:
            return out
    except Exception:
        pass
    return os.environ.get("FINCI_USER") or getpass.getuser()


def draft_standard_suite(
    wb: WorkbookModel,
    *,
    model_ref: str | None = None,
) -> TestSuite:
    """Draft a curated starter set of candidate financial tests from detected workbook concepts.

    All drafted tests have origin='ai_proposed' and approved_by=None until human sign-off.
    """
    anchors = suggest_bindings(wb)
    bindings: dict[str, BindingValue] = dict(anchors)
    tests: list[TestSpec] = []

    if {"total_assets", "total_liabilities", "total_equity"} <= anchors.keys():
        tests.append(
            TestSpec(
                id="bs-balances",
                title="Balance sheet balances in every period",
                kind="identity",
                expr="total_assets == total_liabilities + total_equity",
                for_each="period",
                tolerance=1.0,
                severity="critical",
                origin="ai_proposed",
                reason="Fundamental accounting identity: Assets must equal Liabilities + Equity in every period.",
            )
        )

    if {"cf_ending_cash", "bs_cash"} <= anchors.keys():
        tests.append(
            TestSpec(
                id="cash-ties",
                title="Cash flow ending cash ties to balance sheet cash",
                kind="tie_out",
                expr="cf_ending_cash == bs_cash",
                for_each="period",
                tolerance=1.0,
                severity="critical",
                origin="ai_proposed",
                reason="Three-statement tie-out: Cash Flow statement ending cash must match Balance Sheet cash.",
            )
        )

    if {"revenue", "cogs", "gross_profit"} <= anchors.keys():
        tests.append(
            TestSpec(
                id="gross-profit-identity",
                title="Gross profit equals revenue minus COGS in every period",
                kind="identity",
                expr="gross_profit == revenue - cogs",
                for_each="period",
                tolerance=1.0,
                severity="high",
                origin="ai_proposed",
                reason="Ensures gross profit arithmetic has no silent plug or omitted cost line.",
            )
        )

    if "revenue" in anchors:
        tests.append(
            TestSpec(
                id="revenue-non-negative",
                title="Revenue stays non-negative across all periods",
                kind="bounds",
                target="revenue",
                min=0.0,
                for_each="period",
                tolerance=0.01,
                severity="high",
                origin="ai_proposed",
                reason="Catches sign flips or broken growth links driving negative top-line revenue.",
            )
        )

    if {"revenue", "gross_profit"} <= anchors.keys():
        tests.append(
            TestSpec(
                id="gross-margin-bounds",
                title="Gross margin stays between 0% and 100%",
                kind="bounds",
                expr="0.0 <= gross_profit / revenue <= 1.0",
                for_each="period",
                tolerance=1e-4,
                severity="medium",
                origin="ai_proposed",
                reason="Flags COGS sign errors or runaway cost links producing impossible margins.",
            )
        )

    if "net_leverage" in anchors:
        tests.append(
            TestSpec(
                id="net-leverage-cap",
                title="Net leverage remains at or below 6.0x",
                kind="bounds",
                target="net_leverage",
                min=-2.0,
                max=6.0,
                for_each="period",
                tolerance=0.01,
                severity="high",
                origin="ai_proposed",
                reason="Standard LBO/credit leverage guardrail (adjust ceiling to match credit agreement).",
            )
        )

    if "covenant_headroom" in anchors:
        tests.append(
            TestSpec(
                id="covenant-headroom-positive",
                title="Covenant headroom stays positive in every period",
                kind="bounds",
                target="covenant_headroom",
                min=0.0,
                for_each="period",
                tolerance=0.01,
                severity="critical",
                origin="ai_proposed",
                reason="Flags any period breaching modeled covenant limits.",
            )
        )

    if {"revenue_growth", "equity_irr"} <= anchors.keys():
        tests.append(
            TestSpec(
                id="growth-down-irr-down",
                title="Cutting revenue growth reduces equity IRR",
                kind="sensitivity",
                vary={"input": "revenue_growth", "to": 0.02},
                expect={"output": "equity_irr", "direction": "down"},
                tolerance=1e-5,
                severity="critical",
                origin="ai_proposed",
                reason="Sanity-checks directional wiring between top-line growth and sponsor returns.",
            )
        )
    elif {"revenue_growth", "ebitda"} <= anchors.keys():
        tests.append(
            TestSpec(
                id="growth-down-ebitda-down",
                title="Lowering revenue growth reduces terminal-year EBITDA",
                kind="sensitivity",
                vary={"input": "revenue_growth", "to": 0.01},
                expect={"output": "ebitda", "direction": "down", "period": -1},
                tolerance=1.0,
                severity="high",
                origin="ai_proposed",
                reason="Verifies the revenue growth assumption actually drives operating profit.",
            )
        )

    return TestSuite(
        version=1,
        model=model_ref or wb.path.name,
        tests=tests,
        bindings=bindings,
    )


_SYSTEM_PROMPT = """\
You are a senior financial model reviewer drafting deterministic Financial CI tests.
You will receive a structural summary of an Excel financial model (sheet blocks, period headers,
row labels, cell ranges, and formula templates). Numeric values are intentionally stripped by default.

Your job is ONLY to propose high-signal, deterministic tests in valid JSON matching this schema:
{
  "bindings": {
    "<concept_snake_case>": {
      "ref": "Sheet!C5:G5",
      "sheet": "Sheet",
      "row_label": "Exact Row Label",
      "cols": "C:G"
    }
  },
  "tests": [
    {
      "id": "kebab-case-id",
      "title": "Short human title",
      "kind": "identity | tie_out | bounds | sensitivity | scenario | structural",
      "severity": "critical | high | medium | low",
      "reason": "One-line reason why this check prevents a real modeling error",
      "assert": "concept_a == concept_b + concept_c",
      "for_each": "period",
      "tolerance": 1.0
    }
  ]
}

Rules:
1. Propose 5 to 12 sharp, high-signal tests. Quiet beats noisy.
2. Focus on: accounting identities (BS balances, gross profit, EBITDA, net income), cross-statement tie-outs (ending cash, retained earnings, debt balance, interest expense), directional sensitivities (cutting revenue growth lowers EBITDA or IRR), and sensible structural/range bounds.
3. Every identifier used in `assert`, `target`, `vary.input`, `expect.output`, or `overrides` MUST appear in `bindings`.
4. Ensure all bound ranges used together in one `for_each: period` assertion have the exact same column count.
5. Never invent cells that do not exist in the provided structural summary.
6. Return ONLY raw JSON (no markdown fences, no commentary).
"""


def build_propose_prompt(
    wb: WorkbookModel,
    *,
    include_sample_values: bool = False,
    existing_suite: TestSuite | None = None,
) -> dict[str, Any]:
    """Build the exact system + user prompt payload for an LLM or external coding agent."""
    graph = build_formula_graph(wb)
    summary = build_structural_summary(wb, graph, include_sample_values=include_sample_values)
    suggested = suggest_bindings(wb)

    user_payload: dict[str, Any] = {
        "structural_summary": summary,
        "suggested_bindings": {
            k: v.model_dump(exclude_none=True) for k, v in suggested.items()
        },
    }
    if existing_suite is not None and existing_suite.tests:
        user_payload["existing_test_ids"] = [t.id for t in existing_suite.tests]
        user_payload["instruction"] = (
            "Propose additional non-duplicate tests not already covered by existing_test_ids."
        )

    return {
        "system": _SYSTEM_PROMPT,
        "user": json.dumps(user_payload, indent=2),
        "values_stripped": not include_sample_values,
    }


def _strip_json_fences(raw: str) -> str:
    text = raw.strip()
    m = re.match(r"^```(?:json)?\s*(.*?)\s*```$", text, re.DOTALL)
    return m.group(1).strip() if m else text


def parse_llm_proposal(
    raw_text: str,
    *,
    model_ref: str,
) -> TestSuite:
    """Validate raw JSON/YAML LLM output into an unapproved candidate TestSuite."""
    cleaned = _strip_json_fences(raw_text)
    data = json.loads(cleaned)
    if not isinstance(data, dict):
        raise ValueError("LLM proposal must be a JSON object with 'bindings' and 'tests'")

    raw_tests = data.get("tests", [])
    raw_bindings = data.get("bindings", {})
    if not isinstance(raw_tests, list) or not isinstance(raw_bindings, dict):
        raise ValueError("LLM proposal must contain list 'tests' and dict 'bindings'")

    valid_tests: list[TestSpec] = []
    seen_ids: set[str] = set()
    for item in raw_tests:
        if not isinstance(item, dict):
            continue
        # Enforce governance: LLM can never self-approve!
        item = dict(item)
        item["origin"] = "ai_proposed"
        item.pop("approved_by", None)
        item.pop("approved_on", None)
        try:
            spec = TestSpec.model_validate(item)
        except Exception:
            continue
        if spec.id in seen_ids:
            continue
        seen_ids.add(spec.id)
        valid_tests.append(spec)

    valid_bindings: dict[str, BindingValue] = {}
    for concept, val in raw_bindings.items():
        try:
            if isinstance(val, str):
                valid_bindings[concept] = val
            elif isinstance(val, dict):
                valid_bindings[concept] = BindingAnchor.model_validate(val)
        except Exception:
            continue

    return TestSuite(
        version=1,
        model=model_ref,
        tests=valid_tests,
        bindings=valid_bindings,
    )


def _call_anthropic(system: str, user: str, *, model: str, api_key: str, timeout: float) -> str:
    url = os.environ.get("ANTHROPIC_BASE_URL", "https://api.anthropic.com/v1/messages")
    body = json.dumps({
        "model": model,
        "max_tokens": 4096,
        "system": system,
        "messages": [{"role": "user", "content": user}],
    }).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=body,
        headers={
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        payload = json.loads(resp.read().decode("utf-8"))
    parts = [blk.get("text", "") for blk in payload.get("content", []) if blk.get("type") == "text"]
    return "\n".join(parts)


def _call_openai_compat(
    system: str,
    user: str,
    *,
    model: str,
    api_key: str,
    base_url: str,
    timeout: float,
) -> str:
    url = base_url.rstrip("/") + "/chat/completions"
    body = json.dumps({
        "model": model,
        "temperature": 0.1,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
    }).encode("utf-8")
    headers = {"content-type": "application/json"}
    if api_key:
        headers["authorization"] = f"Bearer {api_key}"
    req = urllib.request.Request(url, data=body, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        payload = json.loads(resp.read().decode("utf-8"))
    return payload["choices"][0]["message"]["content"]


def detect_llm_provider() -> tuple[str, str, str] | None:
    """Detect configured BYOK provider from environment variables: (provider, api_key, default_model)."""
    if os.environ.get("FINCI_LLM_BASE_URL"):
        return (
            "openai_compat",
            os.environ.get("FINCI_LLM_API_KEY", ""),
            os.environ.get("FINCI_LLM_MODEL", "gpt-4o-mini"),
        )
    if os.environ.get("ANTHROPIC_API_KEY"):
        return (
            "anthropic",
            os.environ["ANTHROPIC_API_KEY"],
            os.environ.get("FINCI_LLM_MODEL", "claude-sonnet-4-20250514"),
        )
    if os.environ.get("OPENAI_API_KEY"):
        return (
            "openai",
            os.environ["OPENAI_API_KEY"],
            os.environ.get("FINCI_LLM_MODEL", "gpt-4o-mini"),
        )
    return None


def propose_tests(
    model_path: str | Path,
    *,
    provider: str = "auto",
    llm_model: str | None = None,
    include_sample_values: bool = False,
    existing_suite: TestSuite | None = None,
    timeout: float = 60.0,
) -> tuple[TestSuite, str]:
    """Generate candidate unapproved tests for a workbook via curated library or BYOK LLM.

    Returns `(candidate_suite, source_used)` where `source_used` is e.g. 'curated' or 'anthropic:...'.
    """
    wb = load_model(model_path)
    model_ref = str(Path(model_path).name)

    if provider == "curated" or provider == "offline":
        return draft_standard_suite(wb, model_ref=model_ref), "curated"

    resolved_provider = provider
    api_key = ""
    chosen_model = llm_model or ""

    if provider == "auto":
        detected = detect_llm_provider()
        if detected is None:
            return draft_standard_suite(wb, model_ref=model_ref), "curated"
        resolved_provider, api_key, default_model = detected
        chosen_model = llm_model or default_model
    elif provider == "anthropic":
        api_key = os.environ.get("ANTHROPIC_API_KEY", "")
        if not api_key:
            raise RuntimeError("ANTHROPIC_API_KEY environment variable is required for provider='anthropic'")
        chosen_model = llm_model or os.environ.get("FINCI_LLM_MODEL", "claude-sonnet-4-20250514")
    elif provider == "openai":
        api_key = os.environ.get("OPENAI_API_KEY", "")
        if not api_key:
            raise RuntimeError("OPENAI_API_KEY environment variable is required for provider='openai'")
        chosen_model = llm_model or os.environ.get("FINCI_LLM_MODEL", "gpt-4o-mini")
    elif provider == "openai_compat":
        api_key = os.environ.get("FINCI_LLM_API_KEY", "")
        chosen_model = llm_model or os.environ.get("FINCI_LLM_MODEL", "gpt-4o-mini")
    else:
        raise ValueError(
            f"Unsupported provider {provider!r}; use 'auto', 'curated', 'anthropic', 'openai', or 'openai_compat'"
        )

    prompt = build_propose_prompt(
        wb,
        include_sample_values=include_sample_values,
        existing_suite=existing_suite,
    )

    if resolved_provider == "anthropic":
        raw = _call_anthropic(prompt["system"], prompt["user"], model=chosen_model, api_key=api_key, timeout=timeout)
    elif resolved_provider == "openai":
        base_url = os.environ.get("OPENAI_BASE_URL", "https://api.openai.com/v1")
        raw = _call_openai_compat(
            prompt["system"], prompt["user"], model=chosen_model, api_key=api_key, base_url=base_url, timeout=timeout
        )
    else:
        base_url = os.environ.get("FINCI_LLM_BASE_URL", "http://localhost:11434/v1")
        raw = _call_openai_compat(
            prompt["system"], prompt["user"], model=chosen_model, api_key=api_key, base_url=base_url, timeout=timeout
        )

    candidate = parse_llm_proposal(raw, model_ref=model_ref)
    return candidate, f"{resolved_provider}:{chosen_model}"


def approve_test(
    spec: TestSpec,
    *,
    approver: str | None = None,
    approved_on: str | None = None,
) -> TestSpec:
    """Return a copy of `spec` stamped with explicit human approval metadata."""
    who = approver or current_approver()
    when = approved_on or date.today().isoformat()
    return spec.model_copy(update={"approved_by": who, "approved_on": when})


def merge_suites(base: TestSuite | None, incoming: TestSuite) -> TestSuite:
    """Merge accepted candidate tests and bindings into an existing suite without losing prior tests."""
    if base is None:
        return incoming
    merged_bindings = dict(base.bindings)
    merged_bindings.update(incoming.bindings)
    existing_by_id = {t.id: idx for idx, t in enumerate(base.tests)}
    merged_tests = list(base.tests)
    for t in incoming.tests:
        if t.id in existing_by_id:
            merged_tests[existing_by_id[t.id]] = t
        else:
            merged_tests.append(t)
    return TestSuite(
        version=base.version,
        model=base.model or incoming.model,
        name=base.name or incoming.name,
        include_builtin_structural=base.include_builtin_structural,
        tests=merged_tests,
        bindings=merged_bindings,
    )
