import pytest

from langgraph.types import Command

from excella.tools.charts import plan_chart, create_chart
from fakes import last_tool_result, run_tool_in_agent_graph


@pytest.mark.excel
@pytest.mark.parametrize(
    "scenario, expected_status, expected_reason",
    [
        ("approve", "success", None),
        ("reject", "cancelled", "chart_creation_rejected"),
        ("source_changed", "cancelled", "chart_source_changed"),
        (
            "destination_changed",
            "cancelled",
            "chart_destination_changed",
        ),
        ("unrelated_edit", "success", None),
        ("new_sheet", "success", None),
        (
            "new_sheet_conflict",
            "cancelled",
            "chart_destination_changed",
        ),
        (
            "new_sheet_reject",
            "cancelled",
            "chart_creation_rejected",
        ),
    ],
)
def test_chart_approval(
    new_workbook,
    scenario,
    expected_status,
    expected_reason,
):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            ["Jan", 5000],
            ["Feb", 7500],
        ]
    })

    source = book.sheets["Sales"]
    use_new_sheet = scenario.startswith("new_sheet")

    plan = plan_chart.invoke({
        "workbook_id": workbook_id,
        "sheet_name": "Sales",
        "chart_type": "line",
        "category_column_index": 1,
        "expected_category_header": "Month",
        "series_column_indices": [2],
        "expected_series_headers": ["Sales"],
        "destination": (
            "new_sheet" if use_new_sheet else "same_sheet"
        ),
        "new_sheet_name": (
            "Dashboard" if use_new_sheet else None
        ),
    })

    assert plan["status"] == "ready", plan

    # Execute through the real LangGraph test harness.
    graph, config, state = run_tool_in_agent_graph(
        create_chart,
        {"plan": plan},
        thread_id=f"chart-{scenario}",
    )

    # Verify execution paused for approval.
    approval = state["__interrupt__"][0].value

    assert approval["type"] == "chart_creation_approval"
    assert approval["address"] == plan["destination_address"]

    # No modifications before approval.
    assert source.api.ChartObjects().Count == 0
    assert len(book.sheets) == 1

    # Simulate changes while approval is pending.
    if scenario == "source_changed":
        source.range("A4:B4").value = [["Mar", 6000]]

    elif scenario == "destination_changed":
        anchor = plan["destination_address"].split(":")[0]
        source.range(anchor).value = "Do not cover"

    elif scenario == "unrelated_edit":
        source.range("Z100").value = "Unrelated data"

    elif scenario == "new_sheet_conflict":
        book.sheets.add("Dashboard")

    # Resume the interrupted tool.
    approved = scenario not in (
        "reject",
        "new_sheet_reject",
    )

    state = graph.invoke(
        Command(resume=approved),
        config,
    )

    result = last_tool_result(state)

    assert result["status"] == expected_status, result

    if expected_reason is not None:
        assert result["reason"] == expected_reason

    # Verify the actual workbook state.
    if expected_status == "success":
        destination = book.sheets[
            plan["destination_sheet_name"]
        ]

        assert destination.api.ChartObjects().Count == 1

        chart_object = destination.api.ChartObjects(1)

        assert chart_object.TopLeftCell.Address == (
            plan["destination_address"].split(":")[0]
        )

    else:
        assert source.api.ChartObjects().Count == 0

        if scenario == "new_sheet_conflict":
            assert len(book.sheets) == 2
            assert (
                book.sheets["Dashboard"]
                .api.ChartObjects().Count == 0
            )
        else:
            assert len(book.sheets) == 1

    if scenario == "unrelated_edit":
        assert source.range("Z100").value == "Unrelated data"
