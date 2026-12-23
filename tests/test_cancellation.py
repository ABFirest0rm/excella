"""Unit tests: add_lookup_columns reads the user's decision before anything live.

No Excel: the live validation and the destination inspection are stubbed, so
the tests can change what "live" means while approval is pending.
"""

import itertools

import pytest
from langgraph.func import task
from langgraph.types import Command

from excella.tools import cells, lookups
from excella.tools.cells import CHANGED_MESSAGE, DECLINED_MESSAGE, write_cell
from fakes import last_tool_result, run_tool_in_agent_graph

_threads = itertools.count()

SOURCES = {
    "key": {"sheet_name": "Sales", "column": "A", "header": "Code"},
    "match": {"sheet_name": "Products", "column": "A", "header": "Code"},
    "returns": [{"sheet_name": "Products", "column": "B", "header": "Name"}],
}

READY = {
    "status": "ready", "headers": ["Name"],
    "formulas": ["=XLOOKUP($A2,B,C)"], "sources": SOURCES,
}

ARGS = {
    "plan": {
        "status": "ready", "workbook_id": "1:B.xlsx", "workbook_name": "B.xlsx",
        "sheet_name": "Products", "lookup_column_index": 1,
        "expected_lookup_header": "Code", "return_column_indices": [2],
        "expected_return_headers": ["Name"], "start_row": 2, "end_row": 3,
        "return_last_rows": [3],
    },
    "destination_workbook_id": "1:B.xlsx",
    "destination_sheet_name": "Sales",
    "key_column_index": 1,
    "expected_key_header": "Code",
}


@pytest.fixture
def live(monkeypatch):
    """What a live validation returns now, and how often it ran."""

    state = {"result": READY, "calls": 0}

    def prepare(request):
        state["calls"] += 1
        return state["result"]

    @task
    def inspect(workbook_id, sheet_name, key_column_index, output_columns):
        return {"status": "success", "address": "$D$1:$D$3", "cell_count": 3}

    monkeypatch.setattr(lookups, "prepare_enrichment", prepare)
    monkeypatch.setattr(cells, "inspect_range", inspect)
    # Any live workbook access on these paths is a failure.
    monkeypatch.setattr(cells, "xw", None)

    return state


def start():
    return run_tool_in_agent_graph(
        lookups.add_lookup_columns, ARGS, thread_id=f"cancel-{next(_threads)}"
    )


@pytest.mark.parametrize("now", [
    {"status": "error", "reason": "stale_plan"},
    {"status": "error", "reason": "destination_header_mismatch"},
    {**READY, "formulas": ["=XLOOKUP($A2,D,E)"]},
])
@pytest.mark.parametrize("decision", [False, "y", 1])
def test_rejection_is_never_reported_as_stale(live, now, decision):
    graph, config, state = start()
    assert "__interrupt__" in state

    live["result"] = now
    state = graph.invoke(Command(resume=decision), config)

    assert last_tool_result(state) == {
        "status": "cancelled", "reason": "write_rejected",
        "message": DECLINED_MESSAGE,
    }
    assert "__interrupt__" not in state
    assert live["calls"] == 1  # nothing was revalidated after the answer


@pytest.mark.parametrize("now, reason", [
    ({"status": "error", "reason": "stale_plan"}, "stale_plan"),
    ({"status": "error", "reason": "destination_header_mismatch"},
     "destination_header_mismatch"),
    ({**READY, "formulas": ["=XLOOKUP($A2,D,E)"]}, "stale_plan"),
])
def test_approval_still_revalidates_live_data(live, now, reason):
    graph, config, _ = start()

    live["result"] = now
    result = last_tool_result(graph.invoke(Command(resume=True), config))

    assert result["reason"] == reason
    assert result["message"] == (
        lookups.CONFIRM_MESSAGE
        if reason == "destination_header_mismatch"
        else CHANGED_MESSAGE
    )
    assert live["calls"] == 2


def test_planning_error_asks_for_no_approval(live):
    live["result"] = {"status": "error", "reason": "header_count_mismatch"}

    _, _, state = start()

    assert "__interrupt__" not in state
    assert last_tool_result(state) == live["result"]


def test_write_cell_description_matches_its_behaviour():
    description = write_cell.description

    assert "Refuses" not in description
    assert "approval" in description
