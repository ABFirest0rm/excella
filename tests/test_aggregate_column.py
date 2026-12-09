"""Tests: plan_column_aggregation (offline validation + live planning).

Converted from a print-only script that needed Excella_Test_Workbook.xlsx open.
"""

import pytest

from excella.tools.aggregations import OPERATIONS, plan_column_aggregation


# -- offline ----------------------------------------------------------------------

def test_supported_operations_include_counta():
    assert OPERATIONS == {"SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA"}


@pytest.mark.parametrize(
    "changes, error",
    [
        ({"operation": "MEDIAN"}, "Unsupported operation: MEDIAN"),
        ({"column_index": 0}, "Invalid column index."),
        ({"column_index": 16385}, "Invalid column index."),
    ],
)
def test_invalid_requests_rejected_before_excel(changes, error):
    args = {
        "workbook_id": "1:Never.xlsx",
        "sheet_name": "S",
        "column_index": 5,
        "operation": "SUM",
        "expected_header": "Sales",
    }
    args.update(changes)

    assert plan_column_aggregation.invoke(args) == {"error": error}


# -- live Excel ---------------------------------------------------------------------

def args_for(workbook_id, **changes):
    args = {
        "workbook_id": workbook_id,
        "sheet_name": "Sales_2026",
        "column_index": 5,
        "operation": "SUM",
        "expected_header": "Sales",
    }
    args.update(changes)
    return args


@pytest.mark.excel
def test_sum_plan_is_ready(sales_2026_book):
    _, workbook_id = sales_2026_book

    result = plan_column_aggregation.invoke(args_for(workbook_id))

    assert result["status"] == "ready", result
    assert result["header"] == "Sales"
    assert result["column"] == "E"
    assert result["last_occupied_row"] == 13
    assert result["proposed_range"] == "E2:E13"
    assert result["proposed_formula"] == "=SUM(E2:E13)"
    assert result["proposed_destination"] == "E14"
    assert [c["cell"] for c in result["recent_cells"]] == ["E9", "E10", "E11", "E12", "E13"]


@pytest.mark.excel
def test_operation_is_case_insensitive_and_counta_supported(sales_2026_book):
    _, workbook_id = sales_2026_book

    result = plan_column_aggregation.invoke(args_for(
        workbook_id, column_index=3, expected_header="Product", operation="counta"
    ))

    assert result["status"] == "ready", result
    assert result["proposed_formula"] == "=COUNTA(C2:C13)"


@pytest.mark.excel
def test_existing_total_needs_review(sales_2026_book):
    book, workbook_id = sales_2026_book
    book.sheets["Sales_2026"].range("E14").formula = "=SUM(E2:E13)"

    result = plan_column_aggregation.invoke(args_for(workbook_id))

    assert result["status"] == "needs_review", result
    assert result["reason"] == "last_cell_is_formula"
    assert result["recent_cells"][-1] == {"cell": "E14", "value": 138000.0, "formula": "=SUM(E2:E13)"}


@pytest.mark.excel
def test_header_mismatch(sales_2026_book):
    _, workbook_id = sales_2026_book

    result = plan_column_aggregation.invoke(args_for(workbook_id, expected_header="Profit"))

    assert result["status"] == "header_mismatch"
    assert result["actual_header"] == "Sales"
