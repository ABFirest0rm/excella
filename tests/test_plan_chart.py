import pytest

from excella.schemas import CreateChartArgs
from excella.tools.charts import build_chart_plan


@pytest.mark.excel
@pytest.mark.parametrize(
    "destination, new_name, expected_sheet, expected_address",
    [
        (
            "same_sheet", None,
            "Sales", "$E$2:$L$17",
        ),
        (
            "new_sheet", None,
            "Chart", "$B$2:$I$17",
        ),
        (
            "new_sheet", "Dashboard",
            "Dashboard", "$B$2:$I$17",
        ),
        (
            "new_sheet", "Sales",
            None, None,
        ),
    ],
)
def test_plan_chart(
    new_workbook,
    destination,
    new_name,
    expected_sheet,
    expected_address,
):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales", "Expenses"],
            ["Jan", 5000, 3000],
            ["Feb", 7500, 4500],
            ["Mar", 6000, 3500],
        ]
    })

    sheet = book.sheets["Sales"]

    args = {
        "workbook_id": workbook_id,
        "sheet_name": "Sales",
        "chart_type": "line",
        "category_column_index": 1,
        "expected_category_header": "Month",
        "series_column_indices": [2, 3],
        "expected_series_headers": ["Sales", "Expenses"],
        "destination": destination,
    }

    if new_name is not None:
        args["new_sheet_name"] = new_name

    result = build_chart_plan(CreateChartArgs.model_validate(args))

    if expected_sheet is None:
        assert result["status"] == "error"
        assert result["reason"] == "invalid_destination_sheet"
    else:
        assert result["status"] == "ready"
        assert result["destination_sheet_name"] == expected_sheet
        assert result["destination_address"] == expected_address
        assert result["start_row"] == 2
        assert result["end_row"] == 4

        assert result["chart_title"] == (
            "Sales, Expenses by Month"
        )
        assert result["first_category"] == "Jan"
        assert result["last_category"] == "Mar"

    # Planning must not create charts or worksheets.
    assert sheet.api.ChartObjects().Count == 0
    assert len(book.sheets) == 1


@pytest.mark.excel
def test_plan_chart_avoids_existing_chart(new_workbook):
    book, workbook_id = new_workbook({
        "Sales": [
            ["Month", "Sales"],
            ["Jan", 5000],
            ["Feb", 7500],
        ]
    })

    sheet = book.sheets["Sales"]

    # An existing chart already covers the first placement slot.
    first_slot = sheet.range("$D$2:$K$17")
    sheet.api.ChartObjects().Add(
        first_slot.left,
        first_slot.top,
        first_slot.width,
        first_slot.height,
    )

    result = build_chart_plan(CreateChartArgs(
        workbook_id=workbook_id,
        sheet_name="Sales",
        chart_type="column",
        category_column_index=1,
        expected_category_header="Month",
        series_column_indices=[2],
        expected_series_headers=["Sales"],
    ))

    assert result["status"] == "ready", result
    assert result["destination_address"] == "$D$19:$K$34"
    assert sheet.api.ChartObjects().Count == 1  # planning creates nothing
