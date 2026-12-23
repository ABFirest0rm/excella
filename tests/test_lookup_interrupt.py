"""Live Excel tests: rejection and stale data for add_lookup_columns."""

import itertools

import pytest
from langchain_core.messages import HumanMessage
from langgraph.types import Command

from excella.graph import build_graph
from excella.schemas import ExcelEnvironment
from excella.tools.lookups import add_lookup_columns, plan_lookup
from fakes import (
    ScriptedChatModel, answer, last_tool_result, run_tool_in_agent_graph, tool_call,
)

pytestmark = pytest.mark.excel

_threads = itertools.count()


@pytest.fixture
def pending(new_workbook):
    """An enrichment paused at its approval request."""

    book, workbook_id = new_workbook({
        "Sales": [["Order", "Code"], [1, "P1"], [2, "P2"]],
        "Products": [["Code", "Name"], ["P1", "Pen"], ["P2", "Pad"]],
    })
    plan = plan_lookup.invoke({
        "workbook_id": workbook_id, "sheet_name": "Products",
        "lookup_column_index": 1, "expected_lookup_header": "Code",
        "return_column_indices": [2], "expected_return_headers": ["Name"],
    })
    graph, config, state = run_tool_in_agent_graph(
        add_lookup_columns,
        {
            "plan": plan, "destination_workbook_id": workbook_id,
            "destination_sheet_name": "Sales", "key_column_index": 2,
            "expected_key_header": "Code",
        },
        thread_id=f"lookup-hitl-{next(_threads)}",
    )
    assert state["__interrupt__"][0].value["type"] == "column_range_fill_approval"

    return book, graph, config


def snapshot(book):
    return [(s.name, str(s.used_range.formula)) for s in book.sheets]


def set_cell(sheet, address, value):
    def mutate(book):
        book.sheets[sheet].range(address).value = value
    return mutate


CHANGES = {
    "source grew": (set_cell("Products", "A4", ["P3", "Ink"]), "stale_plan"),
    "source header renamed": (set_cell("Products", "B1", "Title"), "header_mismatch"),
    "key header renamed": (set_cell("Sales", "B1", "SKU"), "destination_header_mismatch"),
    "destination filled": (set_cell("Sales", "C2", "keep me"), "destination_changed"),
}


@pytest.mark.parametrize("change", CHANGES)
def test_rejection_after_a_change_is_still_a_rejection(pending, change):
    book, graph, config = pending
    CHANGES[change][0](book)
    before = snapshot(book)

    result = last_tool_result(graph.invoke(Command(resume=False), config))

    assert (result["status"], result["reason"]) == ("cancelled", "write_rejected")
    assert snapshot(book) == before


def test_rejection_after_the_workbook_is_closed(pending):
    book, graph, config = pending
    book.close()

    result = last_tool_result(graph.invoke(Command(resume=False), config))

    assert result["reason"] == "write_rejected"


@pytest.mark.parametrize("change", CHANGES)
def test_approval_after_a_change_writes_nothing(pending, change):
    book, graph, config = pending
    mutate, reason = CHANGES[change]
    mutate(book)
    before = snapshot(book)

    result = last_tool_result(graph.invoke(Command(resume=True), config))

    assert result.get("reason", result["status"]) == reason
    assert snapshot(book) == before


def test_approval_writes_the_columns(pending):
    book, graph, config = pending

    result = last_tool_result(graph.invoke(Command(resume=True), config))

    assert result["status"] == "success"
    assert book.sheets["Sales"].range("C1:C3").value == ["Name", "Pen", "Pad"]


@pytest.mark.parametrize("sheet, address, column", [
    ("Products", "A1", "A"),  # source match column
    ("Sales", "B1", "B"),     # destination key column
])
def test_renamed_header_is_confirmed_then_reapproved_and_revalidated(
    new_workbook, sheet, address, column
):
    book, workbook_id = new_workbook({
        "Sales": [["Order", "Code"], [1, "P1"], [2, "P2"]],
        "Products": [["Code", "Name"], ["P1", "Pen"], ["P2", "Pad"]],
    })
    keys = {"Products": "Code", "Sales": "Code"}

    def lookup_call(_):
        plan = plan_lookup.invoke({
            "workbook_id": workbook_id, "sheet_name": "Products",
            "lookup_column_index": 1, "expected_lookup_header": keys["Products"],
            "return_column_indices": [2], "expected_return_headers": ["Name"],
        })
        return tool_call(
            "add_lookup_columns", plan=plan,
            destination_workbook_id=workbook_id, destination_sheet_name="Sales",
            key_column_index=2, expected_key_header=keys["Sales"],
        )

    model = ScriptedChatModel(script=[
        lookup_call, answer("Use it?"), lookup_call, answer("Again?"),
        lookup_call, answer("done"),
    ])
    graph = build_graph(model, [add_lookup_columns],
                        environment_provider=lambda: ExcelEnvironment())
    config = {"configurable": {"thread_id": f"lookup-hitl-{next(_threads)}"}}

    def rename(to):
        book.sheets[sheet].range(address).value = to

    def turn(text):
        return graph.invoke({"messages": [HumanMessage(text)]}, config)

    assert "__interrupt__" in turn("add the names")
    rename("Prod")
    state = graph.invoke(Command(resume=True), config)

    result = last_tool_result(state)
    assert result["needs_user_confirmation"] is True
    assert (result["sheet_name"], result["expected_header"], result["actual_header"]) == (
        sheet, "Code", "Prod")
    assert "__interrupt__" not in state
    assert book.sheets["Sales"].range("C1:C3").value == [None] * 3

    # Confirmed retry: a fresh approval naming the new header...
    keys[sheet] = "Prod"
    state = turn("yes, use Prod")
    sources = state["__interrupt__"][0].value["sources"]
    side = sources["match" if sheet == "Products" else "key"]
    assert side == {"sheet_name": sheet, "column": column, "header": "Prod"}

    # ...which is revalidated too.
    rename("Other")
    state = graph.invoke(Command(resume=True), config)
    assert last_tool_result(state)["actual_header"] == "Other"
    assert book.sheets["Sales"].range("C1:C3").value == [None] * 3

    keys[sheet] = "Other"
    assert "__interrupt__" in turn("yes, use Other")
    state = graph.invoke(Command(resume=True), config)

    assert last_tool_result(state)["status"] == "success"
    assert book.sheets["Sales"].range("C1:C3").value == ["Name", "Pen", "Pad"]
