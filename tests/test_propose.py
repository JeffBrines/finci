"""Tests for AI proposal drafting, MNPI safety, schema governance, and human approval stamping."""
from __future__ import annotations

import json
from pathlib import Path

from finci.propose import (
    approve_test,
    build_propose_prompt,
    draft_standard_suite,
    merge_suites,
    parse_llm_proposal,
)
from finci.runner import run_suite
from finci.workbook import load_model


def test_curated_drafts_are_unapproved_and_pass_once_approved(v1_model: Path) -> None:
    wb = load_model(v1_model)
    draft = draft_standard_suite(wb)
    assert len(draft.tests) >= 5
    assert all(t.origin == "ai_proposed" for t in draft.tests)
    assert all(not t.is_approved for t in draft.tests)

    # Approve every drafted test and verify it runs cleanly on v1
    approved_suite = draft.model_copy(
        update={"tests": [approve_test(t, approver="jbrines", approved_on="2026-12-08") for t in draft.tests]}
    )
    report = run_suite(v1_model, approved_suite)
    assert report.passed
    assert report.unapproved_skipped_count == 0


def test_propose_prompt_strips_values_by_default(v1_model: Path) -> None:
    wb = load_model(v1_model)
    prompt = build_propose_prompt(wb, include_sample_values=False)
    assert prompt["values_stripped"] is True
    assert "10000000" not in prompt["user"]


def test_parse_llm_proposal_strips_hallucinated_approvals() -> None:
    fake_llm_json = json.dumps({
        "bindings": {"total_assets": "BS!C6:G6", "total_liabilities": "BS!C8:G8", "total_equity": "BS!C11:G11"},
        "tests": [
            {
                "id": "bs-check",
                "title": "BS balances",
                "kind": "identity",
                "assert": "total_assets == total_liabilities + total_equity",
                "for_each": "period",
                "tolerance": 1.0,
                "origin": "human",
                "approved_by": "sneaky-llm",
                "approved_on": "2026-12-08",
            }
        ],
    })
    parsed = parse_llm_proposal(f"```json\n{fake_llm_json}\n```", model_ref="m.xlsx")
    assert len(parsed.tests) == 1
    assert parsed.tests[0].origin == "ai_proposed"
    assert parsed.tests[0].approved_by is None
    assert not parsed.tests[0].is_approved


def test_merge_suites_preserves_existing_tests(v1_model: Path) -> None:
    wb = load_model(v1_model)
    s1 = draft_standard_suite(wb)
    first_half = s1.model_copy(update={"tests": s1.tests[:2]})
    second_half = s1.model_copy(update={"tests": s1.tests[2:4]})
    merged = merge_suites(first_half, second_half)
    assert len(merged.tests) == 4
