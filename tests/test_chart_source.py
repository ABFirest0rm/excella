import pytest

from excella.schemas import PlanChartArgs
from excella.tools.charts import inspect_chart_source


@pytest.mark.excel
@pytest.mark.parametrize(
    "rows, chart_type, expected",
    [
        (
            [["Jan", 5000], ["Feb", 7500]],
            "line",
            "ready",
        ),
        (
            [["Jan", 5000], ["Feb", None]],
            "line",
            "unequal_column_lengths",
        ),
        (
            [["Jan", 5000], ["Feb", "invalid"]],
            "column",
            "invalid_series_value",
        ),
        (
            [["Jan", 5000], [None, 6000], ["Mar", 7000]],
            "line",
            "invalid_category_value",
        ),
        (
            [["Jan", 5000], ["Feb", -100]],
            "pie",
            "negative_pie_value",
        ),
        (
            [["Jan", 0], ["Feb", 0]],
            "pie",
            "all_zero_pie_values",
        ),
        (
            [["Jan", 5000]],
            "column",
            "ready",
        ),
    ],
)
def test_inspect_chart_source(
    new_workbook, rows, chart_type, expected
):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            *rows,
        ]
    })

    request = PlanChartArgs(
        workbook_id=workbook_id,
        sheet_name="Sales",
        chart_type=chart_type,
        category_column_index=1,
        expected_category_header="Month",
        series_column_indices=[2],
        expected_series_headers=["Sales"],
    )

    result = inspect_chart_source(
        book.sheets["Sales"],
        request,
    )

    if expected == "ready":
        assert result["status"] == "ready"
        assert result["point_count"] == len(rows)
    else:
        assert result["status"] == "error"
        assert result["reason"] == expected
