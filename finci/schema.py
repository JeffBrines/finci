"""Core Pydantic schemas for Financial CI test suites, bindings, verdicts, and diffs."""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any, Literal

import yaml
from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

TestKind = Literal[
    "identity",
    "tie_out",
    "source_reconciliation",
    "bounds",
    "sensitivity",
    "scenario",
    "structural",
    "regression",
]

Severity = Literal["critical", "high", "medium", "low"]
TestOrigin = Literal["human", "ai_proposed", "builtin"]
TestStatus = Literal["pass", "fail", "skipped", "unsupported", "error"]
Direction = Literal["up", "down", "non_increasing", "non_decreasing", "unchanged"]
StructuralCheckType = Literal[
    "no_errors",
    "no_hardcodes_in_formulas",
    "no_hardcodes_in_formula_rows",
    "consistent_row_formulas",
    "no_circular_references",
    "all",
]


class BindingAnchor(BaseModel):
    """Rich concept-to-cell binding that survives layout edits via semantic anchoring."""

    model_config = ConfigDict(extra="forbid")

    ref: str | None = Field(
        default=None,
        description="Direct cell or range reference, e.g. 'BS!E42:P42' or \"'Income Statement'!C5:G5\"",
    )
    defined_name: str | None = Field(
        default=None,
        description="Workbook defined name, e.g. 'RevGrowth'",
    )
    sheet: str | None = Field(
        default=None,
        description="Target sheet name for semantic anchor lookup",
    )
    row_label: str | None = Field(
        default=None,
        description="Row label text matched case-insensitively in the sheet's label columns",
    )
    cols: str | None = Field(
        default=None,
        description="Column span for anchored row, e.g. 'E:P' or single col 'F'",
    )
    period_headers: list[str] | None = Field(
        default=None,
        description="Optional explicit period header labels to align columns",
    )

    @model_validator(mode="after")
    def _validate_target(self) -> "BindingAnchor":
        has_ref = bool(self.ref)
        has_name = bool(self.defined_name)
        has_semantic = bool(self.sheet and self.row_label)
        if not (has_ref or has_name or has_semantic):
            raise ValueError(
                "BindingAnchor requires at least one of 'ref', 'defined_name', or ('sheet' + 'row_label')"
            )
        return self


BindingValue = str | BindingAnchor


class SensitivityVary(BaseModel):
    """Input perturbation specification for a sensitivity test."""

    model_config = ConfigDict(populate_by_name=True, extra="forbid")

    input: str = Field(description="Bound concept name or direct cell ref to vary")
    from_value: float | None = Field(
        default=None,
        alias="from",
        description="Starting value (defaults to workbook's current value if omitted)",
    )
    to_value: float = Field(alias="to", description="Perturbed value to evaluate")


class SensitivityExpect(BaseModel):
    """Expected directional or magnitude response for a sensitivity test."""

    model_config = ConfigDict(extra="forbid")

    output: str = Field(description="Bound concept name or direct cell ref to observe")
    direction: Direction
    min_delta: float | None = Field(
        default=None,
        description="Optional minimum absolute change required",
    )
    max_delta: float | None = Field(
        default=None,
        description="Optional maximum absolute change allowed",
    )
    period: str | int | None = Field(
        default=None,
        description="Optional period label or 0-based index when output is a range",
    )


class TestSpec(BaseModel):
    """Single executable test definition in a Financial CI YAML suite."""

    __test__ = False
    model_config = ConfigDict(populate_by_name=True, extra="forbid")

    id: str = Field(min_length=1, description="Stable test identifier, e.g. 'bs-balances'")
    title: str = Field(min_length=1, description="Human-readable assertion title")
    kind: TestKind
    severity: Severity = "high"
    enabled: bool = True

    # Expression / assertion fields (identity, tie_out, bounds, scenario)
    expr: str | None = Field(
        default=None,
        alias="assert",
        description="Deterministic assertion expression, e.g. 'total_assets == total_liabilities + total_equity'",
    )
    assertions: list[str] | None = Field(
        default=None,
        description="Optional list of assertions (e.g. multiple checks in a scenario test)",
    )
    for_each: Literal["period"] | None = None
    tolerance: float = Field(default=1e-2, ge=0.0)
    rel_tolerance: float | None = Field(default=None, ge=0.0)

    # Tie-out shorthand
    left: str | None = None
    right: str | None = None

    # Bounds & source_reconciliation & regression target fields
    target: str | None = None
    min: float | None = None
    max: float | None = None
    expected: float | list[float] | dict[str, float] | None = None
    period: str | int | None = None
    source_note: str | None = None

    # Sensitivity fields
    vary: SensitivityVary | None = None
    expect: SensitivityExpect | None = None

    # Scenario fields
    overrides: dict[str, float] | None = None

    # Structural check fields
    check: StructuralCheckType | None = None
    sheets: list[str] | None = None
    ignore_cells: list[str] = Field(default_factory=list)
    allowed_literals: list[float] | None = None

    # Regression fields
    baseline_model: str | None = None
    unless_inputs_changed: list[str] = Field(default_factory=list)

    # Governance & provenance ("AI proposes, humans approve")
    reason: str | None = Field(
        default=None,
        description="One-line rationale for why this test matters",
    )
    origin: TestOrigin = "human"
    approved_by: str | None = None
    approved_on: str | None = None

    @field_validator("approved_on", mode="before")
    @classmethod
    def _coerce_approved_on(cls, value: Any) -> str | None:
        if value is None:
            return None
        if isinstance(value, (date, datetime)):
            return value.isoformat()[:10]
        return str(value)

    @property
    def is_approved(self) -> bool:
        """Human/builtin tests are approved by default; AI-proposed tests require explicit sign-off."""
        if self.origin == "ai_proposed":
            return bool(self.approved_by and self.approved_by.strip())
        return True

    @model_validator(mode="after")
    def _validate_kind_fields(self) -> "TestSpec":
        if self.kind == "identity" and not self.expr:
            raise ValueError(f"test '{self.id}' (identity) requires 'assert'")
        if self.kind == "tie_out" and not (self.expr or (self.left and self.right)):
            raise ValueError(f"test '{self.id}' (tie_out) requires 'assert' or both 'left' and 'right'")
        if self.kind == "source_reconciliation" and (self.target is None or self.expected is None):
            raise ValueError(f"test '{self.id}' (source_reconciliation) requires 'target' and 'expected'")
        if self.kind == "bounds" and not (self.expr or (self.target and (self.min is not None or self.max is not None))):
            raise ValueError(f"test '{self.id}' (bounds) requires 'assert' or 'target' with 'min'/'max'")
        if self.kind == "sensitivity" and not (self.vary and self.expect):
            raise ValueError(f"test '{self.id}' (sensitivity) requires 'vary' and 'expect'")
        if self.kind == "scenario" and not (self.overrides and (self.expr or self.assertions)):
            raise ValueError(f"test '{self.id}' (scenario) requires 'overrides' and 'assert'/'assertions'")
        if self.kind == "regression" and not (self.target and (self.expected is not None or self.baseline_model)):
            raise ValueError(f"test '{self.id}' (regression) requires 'target' and 'expected' or 'baseline_model'")
        return self


class TestSuite(BaseModel):
    """Top-level YAML test suite persisted in the customer's repo."""

    __test__ = False
    model_config = ConfigDict(extra="forbid")

    version: int = 1
    model: str | None = Field(
        default=None,
        description="Default workbook path relative to suite file or workspace root",
    )
    name: str | None = None
    include_builtin_structural: bool = Field(
        default=True,
        description="Run quiet built-in structural checks (errors, hardcode breaks, row-pattern breaks)",
    )
    tests: list[TestSpec] = Field(default_factory=list)
    bindings: dict[str, BindingValue] = Field(default_factory=dict)

    @model_validator(mode="after")
    def _unique_ids(self) -> "TestSuite":
        seen: set[str] = set()
        for t in self.tests:
            if t.id in seen:
                raise ValueError(f"Duplicate test id in suite: '{t.id}'")
            seen.add(t.id)
        return self

    def to_yaml(self) -> str:
        """Serialize cleanly to git-friendly YAML preserving spec aliases."""
        data = self.model_dump(by_alias=True, exclude_none=True)
        # Keep output concise when default flags are unchanged
        if data.get("include_builtin_structural") is True:
            data.pop("include_builtin_structural", None)
        for test in data.get("tests", []):
            if test.get("enabled") is True:
                test.pop("enabled", None)
            if not test.get("ignore_cells"):
                test.pop("ignore_cells", None)
            if not test.get("unless_inputs_changed"):
                test.pop("unless_inputs_changed", None)
        return yaml.safe_dump(data, sort_keys=False, allow_unicode=True)

    @classmethod
    def from_yaml_file(cls, path: str | Path) -> "TestSuite":
        p = Path(path)
        raw = yaml.safe_load(p.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            raise ValueError(f"Test suite YAML must be a mapping: {p}")
        return cls.model_validate(raw)


class CellFailure(BaseModel):
    """Exact cell-level failure pointer with expected/actual values and dollar impact."""

    sheet: str
    cell: str
    period: str | None = None
    expected: Any = None
    actual: Any = None
    delta: float | None = None
    dollar_impact: float | None = None
    formula: str | None = None
    message: str


class TestResult(BaseModel):
    """Deterministic verdict for a single test."""

    __test__ = False
    id: str
    title: str
    kind: TestKind
    severity: Severity
    status: TestStatus
    origin: TestOrigin = "human"
    approved_by: str | None = None
    approved_on: str | None = None
    engine_used: str = "cached"
    duration_ms: float = 0.0
    summary: str = ""
    failures: list[CellFailure] = Field(default_factory=list)
    unsupported_functions: list[str] = Field(default_factory=list)
    metadata: dict[str, Any] = Field(default_factory=dict)


class BindingDrift(BaseModel):
    """Detected drift between a stored binding cell reference and its semantic anchor."""

    concept: str
    stored_ref: str
    resolved_ref: str
    row_label: str
    sheet: str


class RunReport(BaseModel):
    """Complete deterministic verification report for a workbook run."""

    schema_version: int = 1
    model_path: str
    suite_path: str | None = None
    ran_at: str
    engine: str
    recalc_available: bool = False
    passed: bool
    total: int
    passed_count: int
    failed_count: int
    skipped_count: int
    unsupported_count: int
    error_count: int
    unapproved_skipped_count: int = 0
    max_dollar_impact: float | None = None
    binding_drifts: list[BindingDrift] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    results: list[TestResult] = Field(default_factory=list)


class CellDiff(BaseModel):
    """Semantic change detected at a single cell between two model versions."""

    sheet: str
    cell: str
    row_label: str | None = None
    period: str | None = None
    change_type: Literal[
        "formula_changed",
        "references_rewired",
        "formula_to_hardcode",
        "hardcode_to_formula",
        "formula_added",
        "formula_removed",
        "input_changed",
        "value_changed",
        "error_introduced",
        "error_resolved",
    ]
    severity: Severity = "medium"
    old_formula: str | None = None
    new_formula: str | None = None
    old_value: Any = None
    new_value: Any = None
    delta: float | None = None
    added_refs: list[str] = Field(default_factory=list)
    removed_refs: list[str] = Field(default_factory=list)
    detail: str = ""


class DiffReport(BaseModel):
    """Semantic logic and value diff between two versions of a workbook."""

    schema_version: int = 1
    old_model: str
    new_model: str
    compared_at: str
    sheets_added: list[str] = Field(default_factory=list)
    sheets_removed: list[str] = Field(default_factory=list)
    sheets_compared: list[str] = Field(default_factory=list)
    logic_changes: list[CellDiff] = Field(default_factory=list)
    input_changes: list[CellDiff] = Field(default_factory=list)
    value_changes_count: int = 0
    top_value_deltas: list[CellDiff] = Field(default_factory=list)
    suite_run: RunReport | None = None
