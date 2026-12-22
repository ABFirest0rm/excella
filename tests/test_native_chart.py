import pytest

from excella.schemas import ChartPlan
from excella.tools.charts import (
    plan_chart,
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

    result = plan_chart.invoke({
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
    })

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
