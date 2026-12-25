"""Offline tests: create_chart's plan -> approve -> execute workflow.

The two Excel-facing steps (build_chart_plan and execute_chart_plan) are
replaced by an in-memory fake workbook, so these run in CI without Excel.
They check the orchestration only: planning once per chart, approval
gating, rejection, multiple charts in one model message and validation.
Real Excel behaviour is covered by the live tests marked ``excel``.
"""

import pytest
from fakes import (
    run_tool_calls_in_agent_graph,
    run_tool_in_agent_graph,
    tool_results,
)
from langchain_core.messages import ToolMessage
from langgraph.types import Command
from pydantic import ValidationError

from excella.cli import print_approval_request
from excella.tools.cells import DECLINED_MESSAGE
from excella.schemas import ChartPlan, CreateChartArgs
from excella.tools import charts
from excella.tools.charts import approval_request, create_chart

BASE_ARGS = {
    "workbook_id": "1:Book.xlsx",
    "sheet_name": "Sales",
    "chart_type": "line",
    "category_column_index": 1,
    "expected_category_header": "Month",
    "series_column_indices": [2, 3],
    "expected_series_headers": ["Sales", "Expenses"],
}

CHART_HEIGHT = 17  # rows per placement slot, like find_chart_placement


def slot_address(slot: int) -> str:
    top = 2 + slot * CHART_HEIGHT
    return f"$E${top}:$L${top + CHART_HEIGHT - 1}"


class FakeWorkbook:
    """Plans charts into the first free slot; execution fills the slot."""

    def __init__(self) -> None:
        self.charts: list[tuple[str, str]] = []  # (address, title)
        self.plan_calls = 0
        self.execute_calls = 0

    def plan(self, request: CreateChartArgs) -> dict:
        self.plan_calls += 1

        return ChartPlan(
            request=request,
            workbook_name="Book.xlsx",
            start_row=2,
            end_row=13,
            first_category="Jan",
            last_category="Dec",
            destination_sheet_name="Sales",
            destination_address=slot_address(len(self.charts)),
            chart_title=request.title or "Sales, Expenses by Month",
            status="ready",
        ).model_dump(exclude_none=True)

    def execute(self, plan: ChartPlan) -> dict:
        self.execute_calls += 1
        occupied = [address for address, _ in self.charts]

        # Mirrors the live post-approval destination check.
        if plan.destination_address in occupied:
            return {"status": "cancelled", "reason": "chart_destination_changed"}

        self.charts.append((plan.destination_address, plan.chart_title))

        return {
            "status": "success",
            "address": plan.destination_address,
            "chart_title": plan.chart_title,
        }


@pytest.fixture
def workbook(monkeypatch) -> FakeWorkbook:
    fake = FakeWorkbook()
    monkeypatch.setattr(charts, "build_chart_plan", fake.plan)
    monkeypatch.setattr(charts, "execute_chart_plan", fake.execute)
    return fake


# -- one chart -------------------------------------------------------------------

def test_approved_chart_is_planned_once_and_created_once(workbook):
    graph, config, state = run_tool_in_agent_graph(
        create_chart, {**BASE_ARGS, "title": "Trend"}, thread_id="offline-approve"
    )

    request = state["__interrupt__"][0].value

    assert request["type"] == "chart_creation_approval"
    assert request["address"] == slot_address(0)
    assert request["first_category"] == "Jan"
    assert request["last_category"] == "Dec"
    assert request["point_count"] == 12
    assert request["series"] == ["Sales", "Expenses"]
    assert workbook.charts == []  # nothing created before approval

    state = graph.invoke(Command(resume=True), config)

    assert tool_results(state)[-1]["status"] == "success"
    assert workbook.charts == [(slot_address(0), "Trend")]

    # The resumed run reused the checkpointed plan instead of re-planning.
    assert workbook.plan_calls == 1
    assert workbook.execute_calls == 1


# Command(resume=None) is not a resume at all in LangGraph, so None is not
# a decision the tool can receive.
@pytest.mark.parametrize("decision", [False, "y", "true", 1])
def test_anything_but_true_rejects(workbook, decision):
    graph, config, _ = run_tool_in_agent_graph(
        create_chart, BASE_ARGS, thread_id=f"offline-reject-{decision!r}"
    )

    state = graph.invoke(Command(resume=decision), config)
    result = tool_results(state)[-1]

    assert result == {
        "status": "cancelled", "reason": "chart_creation_rejected",
        "message": DECLINED_MESSAGE,
    }
    assert workbook.charts == []
    assert workbook.execute_calls == 0


def test_planning_error_is_returned_without_approval(monkeypatch, workbook):
    error = {"status": "error", "reason": "header_mismatch", "column_index": 2}
    monkeypatch.setattr(charts, "build_chart_plan", lambda request: error)

    _, _, state = run_tool_in_agent_graph(
        create_chart, BASE_ARGS, thread_id="offline-plan-error"
    )

    assert "__interrupt__" not in state
    assert tool_results(state)[-1] == error
    assert workbook.execute_calls == 0


def test_invalid_arguments_are_reported_without_planning(workbook):
    _, _, state = run_tool_in_agent_graph(
        create_chart,
        {**BASE_ARGS, "new_sheet_name": "Dashboard"},  # with same_sheet
        thread_id="offline-invalid",
    )

    [message] = [m for m in state["messages"] if isinstance(m, ToolMessage)]

    assert "__interrupt__" not in state
    assert "New worksheet name requires new_sheet destination" in message.content
    assert workbook.plan_calls == 0


# -- several charts in one model message -------------------------------------------

@pytest.mark.parametrize(
    "decisions",
    [(True, True), (True, False), (False, True), (False, False)],
)
def test_multiple_charts_are_approved_and_placed_independently(workbook, decisions):
    calls = [
        ("create_chart", {**BASE_ARGS, "title": "First"}),
        ("create_chart", {**BASE_ARGS, "chart_type": "column", "title": "Second"}),
    ]
    graph, config, state = run_tool_calls_in_agent_graph(
        [create_chart], calls, thread_id=f"offline-multi-{decisions}"
    )

    shown = []

    for decision in decisions:
        request = state["__interrupt__"][0].value
        shown.append((request["chart_title"], request["address"]))
        state = graph.invoke(Command(resume=decision), config)

    assert "__interrupt__" not in state

    # Each chart was planned after the previous one finished, so the
    # second goes below the first only when the first was created.
    second_slot = 1 if decisions[0] else 0
    assert shown == [
        ("First", slot_address(0)),
        ("Second", slot_address(second_slot)),
    ]

    created = [title for (title, _), ok in zip(shown, decisions) if ok]
    assert [title for _, title in workbook.charts] == created

    statuses = [result["status"] for result in tool_results(state)]
    assert statuses == ["success" if ok else "cancelled" for ok in decisions]

    assert workbook.plan_calls == 2
    assert workbook.execute_calls == sum(decisions)


# -- schema validation ------------------------------------------------------------

@pytest.mark.parametrize(
    "changes, message",
    [
        ({"series_column_indices": [2, 2], "expected_series_headers": ["S", "S"]},
         "Duplicate series columns"),
        ({"series_column_indices": [1], "expected_series_headers": ["Month"]},
         "Category column cannot also be a series column"),
        ({"expected_series_headers": ["Sales"]}, "Series header count mismatch"),
        ({"chart_type": "pie"}, "Pie charts require exactly one series"),
        ({"new_sheet_name": "Dashboard"},
         "New worksheet name requires new_sheet destination"),
        ({"series_column_indices": [2, 20000]}, "Invalid series column index"),
        ({"chart_type": "scatter"}, "literal_error"),
        ({"unexpected": True}, "extra_forbidden"),
    ],
)
def test_create_chart_args_reject_invalid_requests(changes, message):
    with pytest.raises(ValidationError) as error:
        CreateChartArgs.model_validate({**BASE_ARGS, **changes})

    assert message in str(error.value)


def test_create_chart_args_accept_new_sheet_with_name():
    args = CreateChartArgs.model_validate({
        **BASE_ARGS,
        "chart_type": "pie",
        "series_column_indices": [2],
        "expected_series_headers": ["Sales"],
        "destination": "new_sheet",
        "new_sheet_name": "Dashboard",
    })

    assert args.destination == "new_sheet"
    assert args.title is None


# -- approval display ---------------------------------------------------------------

def test_cli_shows_first_and_last_category(capsys):
    plan = ChartPlan(
        request=CreateChartArgs.model_validate(BASE_ARGS),
        workbook_name="Book.xlsx",
        start_row=2,
        end_row=14,
        first_category="Jan",
        last_category="Total",
        destination_sheet_name="Sales",
        destination_address="$E$2:$L$17",
        chart_title="Sales, Expenses by Month",
        status="ready",
    )

    print_approval_request(approval_request(plan))
    output = capsys.readouterr().out

    assert "Categories: Month (A2:A14, 13 rows)" in output
    assert "First: Jan" in output
    assert "Last:  Total" in output
    assert "Check that the last row isn't a total." in output
    assert "Sales (B2:B14)" in output
    assert "Expenses (C2:C14)" in output
