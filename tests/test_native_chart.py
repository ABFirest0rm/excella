import pytest

from excella.schemas import ChartPlan, CreateChartArgs
from excella.tools import charts
from excella.tools.charts import (
    build_chart_plan,
    create_native_chart,
)


@pytest.mark.excel
@pytest.mark.parametrize(
    "chart_type, columns, headers, new_sheet, row_count",
    [
        ("line", [2, 3], ["Sales", "Expenses"], False, 3),
        ("column", [2, 3], ["Sales", "Expenses"], False, 3),
        ("bar", [2, 3], ["Sales", "Expenses"], False, 3),
        ("pie", [2], ["Sales"], False, 3),
        ("line", [2, 3], ["Sales", "Expenses"], True, 3),
        ("column", [2], ["Sales"], False, 1),
    ],
)
def test_create_native_chart(
    new_workbook,
    chart_type,
    columns,
    headers,
    new_sheet,
    row_count,
):
    source_name = "Company's Sales" if new_sheet else "Sales"

    rows = [
        ["Jan", 5000, 3000],
        ["Feb", 7500, 4500],
        ["Mar", 6000, 3500],
    ][:row_count]

    book, workbook_id = new_workbook({
        source_name: [
            ["Month", "Sales", "Expenses"],
            *rows,
        ]
    })

    source = book.sheets[source_name]

    result = build_chart_plan(CreateChartArgs.model_validate({
        "workbook_id": workbook_id,
        "sheet_name": source_name,
        "chart_type": chart_type,
        "category_column_index": 1,
        "expected_category_header": "Month",
        "series_column_indices": columns,
        "expected_series_headers": headers,
        "destination": (
            "new_sheet" if new_sheet else "same_sheet"
        ),
    }))

    assert result["status"] == "ready", result

    plan = ChartPlan.model_validate(result)

    if new_sheet:
        destination = book.sheets.add(
            plan.destination_sheet_name
        )
    else:
        destination = source

    result = create_native_chart(
        source,
        destination,
        plan,
    )

    assert result["status"] == "success", result
    assert result["series_count"] == len(columns)
    assert destination.api.ChartObjects().Count == 1

    chart = destination.api.ChartObjects(1).Chart

    assert chart.HasTitle
    assert chart.ChartTitle.Text == plan.chart_title
    assert chart.SeriesCollection().Count == len(columns)

    # Original data must remain unchanged.
    assert source.range("B2").value == 5000

    if new_sheet:
        assert source.api.ChartObjects().Count == 0

        assert book.app.api.WorksheetFunction.CountA(
            destination.used_range.api
        ) == 0


@pytest.mark.excel
def test_failed_verification_deletes_the_chart(new_workbook, monkeypatch):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            ["Jan", 5000],
            ["Feb", 7500],
        ]
    })

    source = book.sheets["Sales"]

    plan = ChartPlan.model_validate(build_chart_plan(CreateChartArgs(
        workbook_id=workbook_id,
        sheet_name="Sales",
        chart_type="line",
        category_column_index=1,
        expected_category_header="Month",
        series_column_indices=[2],
        expected_series_headers=["Sales"],
    )))

    # Simulate a chart whose series do not match the approved ranges.
    monkeypatch.setattr(charts, "verify_chart_series", lambda *args: False)

    result = create_native_chart(source, source, plan)

    assert result["status"] == "error"
    assert result["reason"] == "chart_creation_failed"
    assert result["cleanup_status"] == "success"
    assert source.api.ChartObjects().Count == 0
    assert source.range("B2").value == 5000
