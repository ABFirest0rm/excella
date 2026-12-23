import pytest

from langgraph.types import Command

from excella.tools import charts
from excella.tools.charts import CHART_TYPES, create_chart
from fakes import (
    last_tool_result,
    run_tool_calls_in_agent_graph,
    run_tool_in_agent_graph,
    tool_results,
)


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


@pytest.mark.excel
@pytest.mark.parametrize(
    "scenario, expected_status, expected_reason",
    [
        ("approve", "success", None),
        ("reject", "cancelled", "chart_creation_rejected"),
        ("source_changed", "cancelled", "chart_source_changed"),
        ("last_category_changed", "cancelled", "chart_source_changed"),
        ("header_changed", "cancelled", "chart_source_changed"),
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

    args = chart_args(workbook_id)

    if use_new_sheet:
        args.update(destination="new_sheet", new_sheet_name="Dashboard")

    # create_chart plans, then pauses for approval.
    graph, config, state = run_tool_in_agent_graph(
        create_chart,
        args,
        thread_id=f"chart-{scenario}",
    )

    approval = state["__interrupt__"][0].value

    assert approval["type"] == "chart_creation_approval"
    assert approval["first_category"] == "Jan"
    assert approval["last_category"] == "Feb"
    assert approval["point_count"] == 2
    assert approval["destination_sheet"] == (
        "Dashboard" if use_new_sheet else "Sales"
    )

    # No modifications before approval.
    assert source.api.ChartObjects().Count == 0
    assert len(book.sheets) == 1

    # Simulate changes while approval is pending.
    if scenario == "source_changed":
        source.range("A4:B4").value = [["Mar", 6000]]

    elif scenario == "last_category_changed":
        # Same extent, but the approved preview no longer matches.
        source.range("A3").value = "Total"

    elif scenario == "header_changed":
        source.range("B1").value = "Revenue"

    elif scenario == "destination_changed":
        source.range(anchor(approval["address"])).value = "Do not cover"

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
        destination = book.sheets[approval["destination_sheet"]]

        assert destination.api.ChartObjects().Count == 1

        chart_object = destination.api.ChartObjects(1)

        assert chart_object.TopLeftCell.Address == anchor(approval["address"])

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


@pytest.mark.excel
def test_totals_row_is_shown_not_excluded(new_workbook):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            ["Jan", 5000],
            ["Feb", 7500],
            ["Total", 12500],
        ]
    })

    graph, config, state = run_tool_in_agent_graph(
        create_chart,
        chart_args(workbook_id, chart_type="column"),
        thread_id="chart-totals-row",
    )

    approval = state["__interrupt__"][0].value

    # The whole range is proposed; the preview exposes the totals row.
    assert approval["end_row"] == 4
    assert approval["first_category"] == "Jan"
    assert approval["last_category"] == "Total"

    state = graph.invoke(Command(resume=False), config)

    assert last_tool_result(state)["reason"] == "chart_creation_rejected"
    assert book.sheets["Sales"].api.ChartObjects().Count == 0


# -- several charts requested in one model message ----------------------------------

@pytest.mark.excel
@pytest.mark.parametrize(
    "decisions",
    [(True, True), (True, False), (False, True), (False, False)],
)
def test_multiple_charts_in_one_message(new_workbook, decisions):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales", "Expenses"],
            ["Jan", 5000, 3000],
            ["Feb", 7500, 4500],
            ["Mar", 6000, 3500],
        ]
    })

    sheet = book.sheets["Sales"]

    calls = [
        ("create_chart", chart_args(
            workbook_id,
            series_column_indices=[2, 3],
            expected_series_headers=["Sales", "Expenses"],
            title="Line chart",
        )),
        ("create_chart", chart_args(
            workbook_id,
            chart_type="column",
            title="Column chart",
        )),
    ]

    graph, config, state = run_tool_calls_in_agent_graph(
        [create_chart],
        calls,
        thread_id=f"charts-{decisions}",
    )

    shown = []

    for decision in decisions:
        assert len(state["__interrupt__"]) == 1
        shown.append(state["__interrupt__"][0].value)
        state = graph.invoke(Command(resume=decision), config)

    assert "__interrupt__" not in state

    # Each decision applied to the chart that was shown, in order.
    assert [request["chart_title"] for request in shown] == [
        "Line chart",
        "Column chart",
    ]
    assert [result["status"] for result in tool_results(state)] == [
        "success" if ok else "cancelled" for ok in decisions
    ]

    # The second chart was planned after the first one existed.
    if decisions[0]:
        assert shown[1]["address"] != shown[0]["address"]
        assert shown[1]["address"] == "$E$19:$L$34"
    else:
        assert shown[1]["address"] == shown[0]["address"]

    # The live workbook holds exactly the approved charts, as shown.
    expected = {
        (request["chart_title"], anchor(request["address"]), request["chart_type"])
        for request, ok in zip(shown, decisions)
        if ok
    }

    objects = [
        sheet.api.ChartObjects(i)
        for i in range(1, sheet.api.ChartObjects().Count + 1)
    ]

    actual = {
        (
            obj.Chart.ChartTitle.Text,
            obj.TopLeftCell.Address,
            next(
                name for name, code in CHART_TYPES.items()
                if code == obj.Chart.ChartType
            ),
        )
        for obj in objects
    }

    assert actual == expected

    # Approved charts never overlap.
    if len(objects) == 2:
        first, second = objects
        assert first.Top + first.Height <= second.Top


@pytest.mark.excel
def test_multiple_new_sheet_charts_get_unique_sheets(new_workbook):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            ["Jan", 5000],
            ["Feb", 7500],
        ]
    })

    calls = [
        ("create_chart", chart_args(workbook_id, destination="new_sheet")),
        ("create_chart", chart_args(
            workbook_id, chart_type="pie", destination="new_sheet",
        )),
    ]

    graph, config, state = run_tool_calls_in_agent_graph(
        [create_chart],
        calls,
        thread_id="charts-new-sheets",
    )

    shown = []

    while "__interrupt__" in state:
        shown.append(state["__interrupt__"][0].value)
        state = graph.invoke(Command(resume=True), config)

    assert [request["destination_sheet"] for request in shown] == [
        "Chart",
        "Chart 2",
    ]
    assert [r["status"] for r in tool_results(state)] == ["success", "success"]
    assert [s.name for s in book.sheets] == ["Sales", "Chart 2", "Chart"]

    for name in ("Chart", "Chart 2"):
        assert book.sheets[name].api.ChartObjects().Count == 1


# -- failure after approval ------------------------------------------------------------

@pytest.mark.excel
@pytest.mark.parametrize("destination", ["same_sheet", "new_sheet"])
def test_failed_creation_is_cleaned_up_and_reported(
    new_workbook, monkeypatch, destination,
):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            ["Jan", 5000],
            ["Feb", 7500],
        ]
    })

    # Make post-creation verification fail, as if Excel had bound the
    # series to the wrong ranges.
    monkeypatch.setattr(charts, "verify_chart_series", lambda *args: False)

    graph, config, _ = run_tool_in_agent_graph(
        create_chart,
        chart_args(workbook_id, destination=destination),
        thread_id=f"chart-failure-{destination}",
    )

    state = graph.invoke(Command(resume=True), config)
    result = last_tool_result(state)

    assert result["status"] == "error"
    assert result["reason"] == "chart_creation_failed"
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
