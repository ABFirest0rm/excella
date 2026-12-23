from datetime import datetime

import pytest

from excella.schemas import CreateChartArgs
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

    request = CreateChartArgs(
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
        assert result["first_category"] == rows[0][0]
        assert result["last_category"] == rows[-1][0]
    else:
        assert result["status"] == "error"
        assert result["reason"] == expected


@pytest.mark.excel
@pytest.mark.parametrize(
    "categories, first, last",
    [
        # A totals row is charted as-is, but shown so the user notices it.
        (["Jan", "Feb", "Total"], "Jan", "Total"),
        ([2021, 2022, 2023], "2021", "2023"),
        (
            [datetime(2024, 1, 1), datetime(2024, 2, 1), datetime(2024, 3, 1)],
            "2024-01-01",
            "2024-03-01",
        ),
        (["Q" * 80, "Short"], "Q" * 57 + "...", "Short"),
    ],
)
def test_category_labels_for_approval(new_workbook, categories, first, last):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            *[[category, 100 * (i + 1)] for i, category in enumerate(categories)],
        ]
    })

    request = CreateChartArgs(
        workbook_id=workbook_id,
        sheet_name="Sales",
        chart_type="column",
        category_column_index=1,
        expected_category_header="Month",
        series_column_indices=[2],
        expected_series_headers=["Sales"],
    )

    result = inspect_chart_source(book.sheets["Sales"], request)

    assert result["status"] == "ready", result
    assert result["end_row"] == len(categories) + 1  # no row excluded
    assert result["first_category"] == first
    assert result["last_category"] == last
