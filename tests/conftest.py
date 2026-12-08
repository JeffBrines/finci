"""Shared pytest fixtures for Financial CI tests."""
from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

from examples.build_fixtures import build_operating_model

REPO_ROOT = Path(__file__).resolve().parent.parent
EXAMPLES_DIR = REPO_ROOT / "examples"


@pytest.fixture(scope="session")
def v1_model(tmp_path_factory: pytest.TempPathFactory) -> Path:
    d = tmp_path_factory.mktemp("models")
    return build_operating_model(d / "operating_model_v1.xlsx", inject_v2_bugs=False, populate_cache=True)


@pytest.fixture(scope="session")
def v2_model(tmp_path_factory: pytest.TempPathFactory) -> Path:
    d = tmp_path_factory.mktemp("models")
    return build_operating_model(d / "operating_model_v2.xlsx", inject_v2_bugs=True, populate_cache=True)


@pytest.fixture(scope="session")
def uncached_model(tmp_path_factory: pytest.TempPathFactory) -> Path:
    d = tmp_path_factory.mktemp("models")
    return build_operating_model(d / "operating_model_uncached.xlsx", inject_v2_bugs=False, populate_cache=False)


@pytest.fixture(scope="session")
def example_suite_path() -> Path:
    return EXAMPLES_DIR / "tests" / "operating_model.yaml"


@pytest.fixture()
def unsupported_fn_model(tmp_path: Path) -> Path:
    """Workbook whose output cell depends on OFFSET (unsupported by `formulas`)."""
    p = tmp_path / "offset_model.xlsx"
    wb = Workbook()
    ws_in = wb.active
    ws_in.title = "Inputs"
    ws_in["B2"] = "Growth"
    ws_in["C2"] = 0.08
    ws = wb.create_sheet("Model")
    ws["B2"] = "Base"
    ws["C2"] = 100.0
    ws["B3"] = "DynamicOutput"
    ws["C3"] = "=OFFSET(C2,0,0)*(1+Inputs!C2)"
    wb.save(p)
    wb.close()
    return p


@pytest.fixture()
def circular_and_error_model(tmp_path: Path) -> Path:
    """Workbook containing a circular reference cycle and a #DIV/0! error."""
    p = tmp_path / "circ_err.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Debt"
    ws["B2"] = "Interest"
    ws["C2"] = "=C3*0.1"
    ws["B3"] = "Ending Debt"
    ws["C3"] = "=1000+C2"
    ws["B4"] = "Broken Ratio"
    ws["C4"] = "#DIV/0!"
    wb.save(p)
    wb.close()
    return p
