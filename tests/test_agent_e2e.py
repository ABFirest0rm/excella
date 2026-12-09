"""End-to-end agent test: live Gemini + live Excel (opt-in, paid).

    uv run pytest tests/test_agent_e2e.py --run-gemini --run-excel

Runs the control probe (P106: name, blank price, category) through the real
agent once, reusing the evaluation harness in tests/agent_eval.py. For the
multi-probe comparison, run agent_eval.py directly.
"""

import os

import pytest
from dotenv import load_dotenv

from excel_fixtures import PRODUCT_CATALOGUE, SALES_ORDERS
from excella.graph import TOOLS


pytestmark = [pytest.mark.gemini, pytest.mark.excel]


def test_p106_lookup_is_answered_from_one_execution(new_workbook, isolated_environment, monkeypatch):
    load_dotenv()
    if not (os.getenv("GOOGLE_API_KEY") or os.getenv("GEMINI_API_KEY")):
        pytest.skip("no Gemini API key configured")

    from agent_eval import PROBES, run_probe, seed_p101

    monkeypatch.delenv("EXCELLA_THINKING_LEVEL", raising=False)
    _, sales_id = new_workbook(
        {"Sales": SALES_ORDERS, "Product Catalogue": PRODUCT_CATALOGUE},
        save_as="E2E_Sales.xlsx",
        active_sheet="Sales",
    )

    record = run_probe(
        "default", None, PROBES["D"], 1, {"p101": seed_p101(sales_id)},
        isolated_environment, list(TOOLS),
    )

    assert record.error is None, record.error
    assert record.metrics["correct"], record.metrics["final_text"]
    assert record.metrics["execute_calls"] == 1, record.tool_names
    assert record.invalid_tool_arguments == 0
    assert record.agent_tool_calls <= 6, record.tool_names
