"""Tests: write_cell decision logic (offline) and basic live writes.

Converted from a script that wrote to E14 of the user's open
Excella_Test_Workbook.xlsx. Live writes now go to temporary workbooks only.
Approval round trips against real Excel are in test_write_interrupt.py.

write_cell uses @task and interrupt(), so every call runs inside the real
agent graph (scripted model) via run_tool_in_agent_graph.
"""

import itertools

import pytest
from langgraph.types import Command

import excella.tools.cells as cells
from excella.tools.cells import CHANGED_MESSAGE, DECLINED_MESSAGE, write_cell
from excella.graph import stop_turn
from fakes import (
    FakeApp,
    FakeBook,
    FakeCell,
    FakeSheet,
    FakeXlwings,
    last_tool_result,
    run_tool_in_agent_graph,
)


_threads = itertools.count()


def thread() -> str:
    return f"write-{next(_threads)}"


def write_args(workbook_id, address="E14", value="=SUM(E2:E13)", sheet="Sales_2026"):
    return {
        "workbook_id": workbook_id,
        "sheet_name": sheet,
        "cell_address": address,
        "value": value,
    }


# -- offline (fake worksheet) ---------------------------------------------------------

@pytest.fixture
def fake_sheet(monkeypatch):
    sheet = FakeSheet("Sales_2026", [["Order ID", "Sales"], [1001, 56000]])
    sheet.formula_results["=SUM(B2:B2)"] = 56000
    monkeypatch.setattr(cells, "xw", FakeXlwings([FakeApp(1, [FakeBook("B.xlsx", [sheet])])]))
    return sheet


def test_empty_cell_written_without_approval(fake_sheet):
    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B3", "=SUM(B2:B2)"), thread_id=thread()
    )

    assert "__interrupt__" not in state
    result = last_tool_result(state)
    assert result["status"] == "success"
    assert result["formula"] == "=SUM(B2:B2)"
    assert fake_sheet.formulas[(3, 2)] == "=SUM(B2:B2)"


def test_identical_content_is_unchanged(fake_sheet):
    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 56000), thread_id=thread()
    )

    assert last_tool_result(state)["status"] == "unchanged"
    assert fake_sheet.writes == []


def test_occupied_cell_requires_approval(fake_sheet):
    graph, config, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99), thread_id=thread()
    )

    request = state["__interrupt__"][0].value
    assert request["type"] == "overwrite_approval"
    assert request["address"] == "B2"
    assert request["existing_value"] == 56000
    assert request["proposed_value"] == 99
    assert fake_sheet.writes == []  # nothing written while waiting


@pytest.mark.parametrize(
    "decision, status, final_value",
    [(True, "success", 99), (False, "cancelled", 56000), ("yes", "cancelled", 56000)],
)
def test_approval_decision(fake_sheet, decision, status, final_value):
    graph, config, _ = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99), thread_id=thread()
    )

    state = graph.invoke(Command(resume=decision), config)

    result = last_tool_result(state)
    assert result["status"] == status
    if status == "cancelled":
        # Only an explicit True approves; anything else is a rejection.
        assert result["reason"] == "overwrite_rejected"
    assert fake_sheet.values[(2, 2)] == final_value


def test_change_during_approval_cancels_write(fake_sheet):
    graph, config, _ = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99), thread_id=thread()
    )

    fake_sheet.values[(2, 2)] = 70000  # someone edits the cell meanwhile
    state = graph.invoke(Command(resume=True), config)

    result = last_tool_result(state)
    assert result == {
        "status": "cancelled", "reason": "cell_content_changed", "message": CHANGED_MESSAGE,
    }
    assert fake_sheet.values[(2, 2)] == 70000


def test_write_uses_the_cell_address_shown_in_approval(fake_sheet, monkeypatch):
    original_range = fake_sheet.range
    named_address = "B2"

    def resolve(address, end=None):
        return original_range(named_address if address == "NamedCell" else address, end)

    monkeypatch.setattr(fake_sheet, "range", resolve)
    graph, config, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "NamedCell", 99), thread_id=thread()
    )
    assert state["__interrupt__"][0].value["address"] == "B2"
    fake_sheet.values[(3, 2)] = 56000
    named_address = "B3"
    result = last_tool_result(graph.invoke(Command(resume=True), config))

    assert result["status"] == "success"
    assert fake_sheet.values[(2, 2)] == 99
    assert fake_sheet.values[(3, 2)] == 56000


@pytest.mark.parametrize("decision", [False, "y"])
def test_rejection_needs_no_live_excel(fake_sheet, monkeypatch, decision):
    graph, config, _ = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99), thread_id=thread()
    )

    monkeypatch.setattr(cells, "xw", None)  # any live access would fail
    state = graph.invoke(Command(resume=decision), config)

    assert last_tool_result(state) == {
        "status": "cancelled", "reason": "overwrite_rejected",
        "message": DECLINED_MESSAGE,
    }


def test_approval_still_needs_the_live_workbook(fake_sheet, monkeypatch):
    graph, config, _ = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99), thread_id=thread()
    )

    monkeypatch.setattr(cells, "xw", FakeXlwings([]))
    state = graph.invoke(Command(resume=True), config)

    result = last_tool_result(state)
    assert (result["status"], result["reason"]) == ("error", "excel_operation_failed")
    assert fake_sheet.writes == []


def test_missing_worksheet_is_reported_not_raised(fake_sheet):
    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99, sheet="Nope"), thread_id=thread()
    )

    assert last_tool_result(state)["reason"] == "excel_operation_failed"


def test_write_failure_after_assignment_warns_of_possible_changes(fake_sheet, monkeypatch):
    original = FakeCell.value

    def fail_after_write(cell, value):
        original.fset(cell, value)
        raise RuntimeError("Excel lost connection after the assignment")

    monkeypatch.setattr(FakeCell, "value", original.setter(fail_after_write))
    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B3", 99), thread_id=thread()
    )
    result = last_tool_result(state)
    assert result["status"] == "error"
    assert result["workbook_may_be_modified"] is True
    assert fake_sheet.writes == [(3, 2, 99)]


# -- live Excel ---------------------------------------------------------------------

@pytest.mark.excel
def test_live_formula_written_to_empty_cell(sales_2026_book):
    book, workbook_id = sales_2026_book

    _, _, state = run_tool_in_agent_graph(write_cell, write_args(workbook_id), thread_id=thread())

    result = last_tool_result(state)
    assert "__interrupt__" not in state
    assert result["status"] == "success", result
    assert result["address"] == "E14"
    assert result["formula"] == "=SUM(E2:E13)"
    assert result["value"] == 138000.0
    assert book.sheets["Sales_2026"].range("E14").formula == "=SUM(E2:E13)"


@pytest.mark.excel
@pytest.mark.parametrize(
    "value, data_type",
    [("Reviewed", "text"), (42, "number"), (True, "boolean")],
)
def test_live_value_types(sales_2026_book, value, data_type):
    book, workbook_id = sales_2026_book

    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args(workbook_id, "J2", value), thread_id=thread()
    )

    result = last_tool_result(state)
    assert result["status"] == "success", result
    assert result["data_type"] == data_type
    assert book.sheets["Sales_2026"].range("J2").value == value


@pytest.mark.excel
def test_live_identical_formula_is_unchanged(sales_2026_book):
    book, workbook_id = sales_2026_book
    book.sheets["Sales_2026"].range("E14").formula = "=SUM(E2:E13)"

    _, _, state = run_tool_in_agent_graph(write_cell, write_args(workbook_id), thread_id=thread())

    assert "__interrupt__" not in state
    assert last_tool_result(state)["status"] == "unchanged"


@pytest.mark.excel
def test_live_multi_cell_address_rejected(sales_2026_book):
    _, workbook_id = sales_2026_book

    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args(workbook_id, "E14:E15", 1), thread_id=thread()
    )

    assert last_tool_result(state) == {"status": "error", "reason": "invalid_cell_address"}


@pytest.mark.excel
def test_live_missing_sheet_reports_failure(sales_2026_book):
    _, workbook_id = sales_2026_book

    _, _, state = run_tool_in_agent_graph(
        write_cell, write_args(workbook_id, sheet="Nope"), thread_id=thread()
    )

    result = last_tool_result(state)
    assert result["status"] == "error"
    assert result["reason"] == "excel_operation_failed"


def test_description_matches_its_behaviour():
    assert "Refuses" not in write_cell.description
    assert "approval" in write_cell.description


def test_stopping_at_the_real_approval_closes_the_call(fake_sheet):
    graph, config, state = run_tool_in_agent_graph(
        write_cell, write_args("1:B.xlsx", "B2", 99), thread_id=thread()
    )
    assert "__interrupt__" in state

    stop_turn(graph, config, at_approval=True)

    snapshot = graph.get_state(config)
    assert last_tool_result(snapshot.values)["reason"] == "overwrite_rejected"
    assert not any(task.interrupts for task in snapshot.tasks)
    assert fake_sheet.writes == []
