"""Live Excel tests: create_chart draws at once and never covers content."""

import pytest

from excella.schemas import ChartPlan, CreateChartArgs
from excella.tools import charts
from excella.tools.cells import write_cell
from excella.tools.charts import (
    CHART_TYPES, build_chart_plan, create_chart, execute_chart_plan,
)
from fakes import (
    last_tool_result, run_tool_calls_in_agent_graph, run_tool_in_agent_graph,
    tool_results,
)

pytestmark = pytest.mark.excel


def chart_args(workbook_id: str, **overrides) -> dict:
    return {
        "workbook_id": workbook_id,
        "sheet_name": "Sales",
        "chart_type": "line",
        "category_column_index": 1,
        "expected_category_header": "Month",
        "series_column_indices": [2],
        "expected_series_headers": ["Sales"],
        **overrides,
    }


def anchor(address: str) -> str:
    return address.split(":")[0]


@pytest.fixture
def sales(new_workbook):
    return new_workbook({
        "Sales": [["Month", "Sales", "Expenses"],
                  ["Jan", 5000, 3000], ["Feb", 7500, 4500]],
    })


@pytest.mark.parametrize("extra, sheet", [
    ({}, "Sales"),
    ({"destination": "new_sheet", "new_sheet_name": "Dashboard"}, "Dashboard"),
])
def test_chart_is_created_without_asking(sales, extra, sheet):
    book, workbook_id = sales

    _, _, state = run_tool_in_agent_graph(
        create_chart, chart_args(workbook_id, **extra), thread_id=f"chart-{sheet}",
    )
    result = last_tool_result(state)

    assert "__interrupt__" not in state
    assert result["status"] == "success", result
    objects = book.sheets[sheet].api.ChartObjects()
    assert objects.Count == 1
    assert objects.Item(1).TopLeftCell.Address == anchor(result["address"])


def test_several_charts_in_one_message_never_overlap(sales):
    book, workbook_id = sales
    calls = [
        ("create_chart", chart_args(workbook_id, title="Line chart")),
        ("create_chart", chart_args(
            workbook_id, chart_type="column", title="Column chart")),
    ]

    _, _, state = run_tool_calls_in_agent_graph(
        [create_chart], calls, thread_id="charts-two",
    )

    assert "__interrupt__" not in state
    assert [r["status"] for r in tool_results(state)] == ["success", "success"]
    objects = book.sheets["Sales"].api.ChartObjects()
    first, second = objects.Item(1), objects.Item(2)
    assert [first.Chart.ChartType, second.Chart.ChartType] == [
        CHART_TYPES["line"], CHART_TYPES["column"]]
    assert first.Top + first.Height <= second.Top


def test_several_new_sheet_charts_get_unique_sheets(sales):
    book, workbook_id = sales
    calls = [
        ("create_chart", chart_args(workbook_id, destination="new_sheet")),
        ("create_chart", chart_args(
            workbook_id, chart_type="pie", destination="new_sheet")),
    ]

    _, _, state = run_tool_calls_in_agent_graph(
        [create_chart], calls, thread_id="charts-new-sheets",
    )

    assert [r["status"] for r in tool_results(state)] == ["success", "success"]
    assert [s.name for s in book.sheets] == ["Sales", "Chart 2", "Chart"]


def cover_destination(book, plan):
    book.sheets["Sales"].range(anchor(plan.destination_address)).value = "Do not cover"


# A redo draws a plan long after it was made, so the plan is rechecked.
@pytest.mark.parametrize("change, new_sheet, reason", [
    (lambda b, p: b.sheets["Sales"].range("A4:B4").__setattr__("value", [["Mar", 1]]),
     False, "chart_source_changed"),
    (lambda b, p: b.sheets["Sales"].range("A3").__setattr__("value", "Total"),
     False, "chart_source_changed"),
    (lambda b, p: b.sheets["Sales"].range("B1").__setattr__("value", "Revenue"),
     False, "chart_source_changed"),
    (cover_destination, False, "chart_destination_changed"),
    (lambda b, p: b.sheets.add("Dashboard"), True, "chart_destination_changed"),
    (lambda b, p: b.sheets["Sales"].range("Z100").__setattr__("value", "x"), False, None),
], ids=["rows-added", "last-category", "header", "destination", "sheet-name", "unrelated"])
def test_plan_is_rechecked_before_drawing(sales, change, new_sheet, reason):
    book, workbook_id = sales
    extra = {"destination": "new_sheet", "new_sheet_name": "Dashboard"} if new_sheet else {}
    plan = ChartPlan.model_validate(build_chart_plan(
        CreateChartArgs.model_validate(chart_args(workbook_id, **extra))))

    change(book, plan)
    result = execute_chart_plan(plan)

    drawn = sum(s.api.ChartObjects().Count for s in book.sheets)
    if reason is None:
        assert result["status"] == "success" and drawn == 1
    else:
        assert (result["status"], result["reason"]) == ("cancelled", reason)
        assert "approval" not in result["message"]
        assert drawn == 0


@pytest.mark.parametrize("destination", ["same_sheet", "new_sheet"])
def test_failed_creation_is_cleaned_up_and_reported(sales, monkeypatch, destination):
    book, workbook_id = sales

    # Make post-creation verification fail, as if Excel had bound the
    # series to the wrong ranges.
    monkeypatch.setattr(charts, "verify_chart_series", lambda *args: False)

    _, _, state = run_tool_in_agent_graph(
        create_chart, chart_args(workbook_id, destination=destination),
        thread_id=f"chart-failure-{destination}",
    )
    result = last_tool_result(state)

    assert (result["status"], result["reason"]) == ("error", "chart_creation_failed")
    assert result["cleanup_status"] == "success"
    assert result["workbook_may_be_modified"] is True

    # The partially built chart was deleted.
    assert book.sheets["Sales"].api.ChartObjects().Count == 0

    if destination == "new_sheet":
        # The new worksheet is kept, empty, and reported.
        assert result["new_sheet_created"] is True
        assert result["worksheet_cleanup_status"] == "retained_for_safety"
        assert book.sheets["Chart"].api.ChartObjects().Count == 0
    else:
        assert len(book.sheets) == 1


def test_failed_chart_stops_the_rest_of_the_response(sales, monkeypatch):
    book, workbook_id = sales
    monkeypatch.setattr(charts, "verify_chart_series", lambda *args: False)

    _, _, state = run_tool_calls_in_agent_graph(
        [create_chart, write_cell],
        [("create_chart", chart_args(workbook_id)),
         ("write_cell", {"workbook_id": workbook_id, "sheet_name": "Sales",
                         "cell_address": "H20", "value": "later"})],
        thread_id="chart-failure-skips",
    )

    failed, skipped = tool_results(state)
    assert failed["workbook_may_be_modified"] is True
    assert skipped["reason"] == "skipped_after_partial_change"
    assert book.sheets["Sales"].range("H20").value is None
