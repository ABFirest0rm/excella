"""Live Excel tests: human approval of overwrites through the real agent graph.

Converted from an interactive script (input()) that wrote to the user's open
workbook. Each test now uses a temporary workbook and resumes the graph with
Command(resume=...), covering approval, rejection and a stale approval (the
cell changed while approval was pending).
"""

import itertools

import pytest
from langchain_core.messages import HumanMessage
from langgraph.types import Command

from excella import cli
from excella.graph import build_graph
from excella.schemas import ExcelEnvironment
from excella.tools.cells import CHANGED_MESSAGE, DECLINED_MESSAGE, write_cell
from fakes import (
    ScriptedChatModel, answer, last_tool_result, multi_tool_call,
    run_tool_in_agent_graph,
)


pytestmark = pytest.mark.excel

_threads = itertools.count()


@pytest.fixture
def occupied(sales_2026_book):
    """A workbook whose E14 already holds a total formula."""

    book, workbook_id = sales_2026_book
    sheet = book.sheets["Sales_2026"]
    sheet.range("E14").formula = "=SUM(E2:E13)"
    return sheet, workbook_id


def start_overwrite(workbook_id):
    return run_tool_in_agent_graph(
        write_cell,
        {
            "workbook_id": workbook_id,
            "sheet_name": "Sales_2026",
            "cell_address": "E14",
            "value": "=AVERAGE(E2:E13)",
        },
        thread_id=f"hitl-{next(_threads)}",
    )


def test_overwrite_pauses_with_approval_request(occupied):
    sheet, workbook_id = occupied

    graph, config, state = start_overwrite(workbook_id)

    request = state["__interrupt__"][0].value
    assert request == {
        "type": "overwrite_approval",
        "workbook_id": workbook_id,
        "sheet_name": "Sales_2026",
        "address": "E14",
        "existing_value": 138000.0,
        "existing_formula": "=SUM(E2:E13)",
        "proposed_value": "=AVERAGE(E2:E13)",
    }
    assert graph.get_state(config).next == ("tools",)
    assert sheet.range("E14").formula == "=SUM(E2:E13)"  # untouched while pending


def test_approved_overwrite_is_written_and_verified(occupied):
    sheet, workbook_id = occupied
    graph, config, _ = start_overwrite(workbook_id)

    state = graph.invoke(Command(resume=True), config)

    result = last_tool_result(state)
    assert result["status"] == "success", result
    assert result["formula"] == "=AVERAGE(E2:E13)"
    assert result["value"] == 11500.0
    assert sheet.range("E14").formula == "=AVERAGE(E2:E13)"


def test_rejected_overwrite_leaves_cell_unchanged(occupied):
    sheet, workbook_id = occupied
    graph, config, _ = start_overwrite(workbook_id)

    state = graph.invoke(Command(resume=False), config)

    assert last_tool_result(state) == {
        "status": "cancelled", "reason": "overwrite_rejected", "message": DECLINED_MESSAGE,
    }
    assert sheet.range("E14").formula == "=SUM(E2:E13)"


def test_stale_approval_is_cancelled(occupied):
    sheet, workbook_id = occupied
    graph, config, _ = start_overwrite(workbook_id)

    # The user edits the cell in Excel while the approval is pending.
    sheet.range("E14").value = 5

    state = graph.invoke(Command(resume=True), config)

    assert last_tool_result(state) == {
        "status": "cancelled", "reason": "cell_content_changed", "message": CHANGED_MESSAGE,
    }
    assert sheet.range("E14").value == 5  # the user's edit survives


def test_conversation_continues_after_rejection(occupied):
    _, workbook_id = occupied
    graph, config, _ = start_overwrite(workbook_id)

    state = graph.invoke(Command(resume=False), config)

    assert state["messages"][-1].content == "done"
    assert "__interrupt__" not in state


def close_book(sheet):
    sheet.book.close()


def delete_sheet(sheet):
    sheet.book.sheets.add("Spare")
    sheet.delete()


def change_cell(sheet):
    sheet.range("E14").value = 1


@pytest.mark.parametrize("disturb", [close_book, delete_sheet, change_cell])
def test_rejection_is_clear_whatever_happened_to_the_workbook(occupied, disturb):
    sheet, workbook_id = occupied
    graph, config, _ = start_overwrite(workbook_id)

    disturb(sheet)
    state = graph.invoke(Command(resume=False), config)

    assert last_tool_result(state) == {
        "status": "cancelled", "reason": "overwrite_rejected",
        "message": DECLINED_MESSAGE,
    }


@pytest.mark.parametrize("disturb", [close_book, delete_sheet])
def test_approval_after_the_target_disappeared_is_an_error(occupied, disturb):
    sheet, workbook_id = occupied
    graph, config, _ = start_overwrite(workbook_id)

    disturb(sheet)
    state = graph.invoke(Command(resume=True), config)

    result = last_tool_result(state)
    assert (result["status"], result["reason"]) == ("error", "excel_operation_failed")


def test_ctrl_c_leaves_the_cell_and_the_next_overwrite_works(occupied, monkeypatch):
    sheet, workbook_id = occupied

    def overwrite(value):
        return ("write_cell", {
            "workbook_id": workbook_id, "sheet_name": "Sales_2026",
            "cell_address": "E14", "value": value,
        })

    later = ("write_cell", {
        "workbook_id": workbook_id, "sheet_name": "Sales_2026",
        "cell_address": "H20", "value": "later",
    })
    model = ScriptedChatModel(script=[
        multi_tool_call(overwrite("=MAX(E2:E13)"), later),
        multi_tool_call(overwrite("=MIN(E2:E13)")),
        answer("Done."),
    ])
    graph = build_graph(model, [write_cell],
                        environment_provider=lambda: ExcelEnvironment())
    config = {"configurable": {"thread_id": f"hitl-{next(_threads)}"}}
    replies = iter([KeyboardInterrupt(), "y"])

    def fake_input(_):
        reply = next(replies)
        if isinstance(reply, BaseException):
            raise reply
        return reply

    monkeypatch.setattr("builtins.input", fake_input)

    with pytest.raises(KeyboardInterrupt):
        cli.run_turn(graph, {"messages": [HumanMessage("max")]}, config, None)

    assert sheet.range("E14").formula == "=SUM(E2:E13)"
    assert sheet.range("H20").value is None

    cli.run_turn(graph, {"messages": [HumanMessage("min")]}, config, None)

    assert sheet.range("E14").formula == "=MIN(E2:E13)"
    assert sheet.range("H20").value is None
