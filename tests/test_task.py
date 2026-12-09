"""Unit tests: @task results survive interrupt/resume.

write_cell relies on this: it snapshots the cell inside a @task before asking
for approval. When the graph resumes, the node re-runs from the top, but the
task's recorded result is replayed instead of re-reading the cell. That is how
write_cell can detect that the cell changed while approval was pending.
"""

from typing import TypedDict

from langgraph.checkpoint.memory import InMemorySaver
from langgraph.func import task
from langgraph.graph import END, START, StateGraph
from langgraph.types import Command, interrupt


class TaskState(TypedDict):
    original: object
    current: object
    decision: object


def build(cell: dict, reads: list):
    @task
    def read_cell():
        reads.append(cell["value"])
        return cell["value"]

    def approval_node(state: TaskState) -> dict:
        original = read_cell().result()
        decision = interrupt({"original_value": original})
        return {"original": original, "current": cell["value"], "decision": decision}

    builder = StateGraph(TaskState)
    builder.add_node("approval", approval_node)
    builder.add_edge(START, "approval")
    builder.add_edge("approval", END)
    return builder.compile(checkpointer=InMemorySaver())


def test_task_result_is_replayed_after_resume():
    cell = {"value": 1234}
    reads: list = []
    graph = build(cell, reads)
    config = {"configurable": {"thread_id": "task"}}

    first = graph.invoke({"original": None, "current": None, "decision": None}, config)
    assert first["__interrupt__"][0].value == {"original_value": 1234}

    # Someone clears the cell while approval is pending.
    cell["value"] = None

    final = graph.invoke(Command(resume=True), config)

    # The snapshot was taken once and replayed, not re-read.
    assert reads == [1234]
    assert final["original"] == 1234
    assert final["current"] is None
    assert final["decision"] is True
