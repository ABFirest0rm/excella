"""Unit tests: LangGraph interrupt/resume, the mechanism behind approvals.

Converted from an interactive learning script: the human's answer is now
supplied with Command(resume=...) instead of input().
"""

from typing import TypedDict

import pytest
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.graph import END, START, StateGraph
from langgraph.types import Command, interrupt


class ApprovalState(TypedDict):
    cell: str
    old_value: str
    new_value: str
    status: str


def approval_node(state: ApprovalState) -> dict:
    decision = interrupt({
        "question": f"Overwrite {state['cell']}?",
        "old_value": state["old_value"],
        "new_value": state["new_value"],
    })

    return {"status": "approved" if decision else "rejected"}


def build():
    builder = StateGraph(ApprovalState)
    builder.add_node("approval", approval_node)
    builder.add_edge(START, "approval")
    builder.add_edge("approval", END)
    return builder.compile(checkpointer=InMemorySaver())


INITIAL = {
    "cell": "E14",
    "old_value": "=SUM(E2:E13)",
    "new_value": "=AVERAGE(E2:E13)",
    "status": "pending",
}


def test_graph_pauses_with_approval_request():
    graph = build()
    config = {"configurable": {"thread_id": "pause"}}

    result = graph.invoke(INITIAL, config=config)

    request = result["__interrupt__"][0].value
    assert request == {
        "question": "Overwrite E14?",
        "old_value": "=SUM(E2:E13)",
        "new_value": "=AVERAGE(E2:E13)",
    }
    assert result["status"] == "pending"


@pytest.mark.parametrize("decision, expected", [(True, "approved"), (False, "rejected")])
def test_resume_applies_human_decision(decision, expected):
    graph = build()
    config = {"configurable": {"thread_id": f"resume-{decision}"}}

    graph.invoke(INITIAL, config=config)
    resumed = graph.invoke(Command(resume=decision), config=config)

    assert resumed["status"] == expected
    assert "__interrupt__" not in resumed
