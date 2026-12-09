"""Live Excel tests: plan_lookup against real worksheets.

Change from the original script: noncontiguous return columns are now
accepted (execute_lookup groups them), so that case asserts "ready"
instead of the old "noncontiguous_return_columns" error.
"""

import pytest

from excella.tools.lookups import plan_lookup


pytestmark = pytest.mark.excel


@pytest.fixture
def base_args(lookup_workbooks):
    return {
        "workbook_id": lookup_workbooks["sales_id"],
        "sheet_name": "Product Catalogue",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [3],
        "expected_return_headers": ["Unit Price"],
    }


def test_single_column_planning(base_args):
    result = plan_lookup.invoke(base_args)

    assert result["status"] == "ready", result
    assert result["start_row"] == 2
    assert result["end_row"] == 8
    assert result["lookup_column_index"] == 1
    assert result["return_column_indices"] == [3]


def test_multiple_contiguous_return_columns(base_args):
    result = plan_lookup.invoke({
        **base_args,
        "return_column_indices": [2, 3, 4],
        "expected_return_headers": ["Product Name", "Unit Price", "Category"],
    })

    assert result["status"] == "ready", result
    assert result["return_column_indices"] == [2, 3, 4]
    assert (result["start_row"], result["end_row"]) == (2, 8)
    assert result["return_last_rows"] == [8, 8, 8]


def test_noncontiguous_return_columns_now_ready(base_args):
    result = plan_lookup.invoke({
        **base_args,
        "return_column_indices": [4, 2],
        "expected_return_headers": ["Category", "Product Name"],
    })

    assert result["status"] == "ready", result
    assert result["return_column_indices"] == [4, 2]
    assert result["return_last_rows"] == [8, 8]


@pytest.mark.parametrize(
    "overrides, reason",
    [
        ({"return_column_indices": [], "expected_return_headers": []}, "no_return_columns"),
        (
            {"return_column_indices": [2, 3], "expected_return_headers": ["Product Name"]},
            "header_count_mismatch",
        ),
        ({"lookup_column_index": 0}, "invalid_column_index"),
        ({"return_column_indices": [16385]}, "invalid_column_index"),
        (
            {"return_column_indices": [2, 2], "expected_return_headers": ["Product Name"] * 2},
            "duplicate_return_columns",
        ),
    ],
)
def test_invalid_arguments(base_args, overrides, reason):
    result = plan_lookup.invoke({**base_args, **overrides})

    assert result["status"] == "error", result
    assert result["reason"] == reason, result


@pytest.mark.parametrize(
    "overrides, column",
    [
        ({"expected_lookup_header": "Employee ID"}, 1),
        ({"expected_return_headers": ["Salary"]}, 3),
    ],
)
def test_header_mismatches(base_args, overrides, column):
    result = plan_lookup.invoke({**base_args, **overrides})

    assert result["status"] == "header_mismatch", result
    assert result["column_index"] == column, result


def test_boundaries(new_workbook):
    book, workbook_id = new_workbook({"Data": [
        ["Product ID", "Unit Price"],
        ["P101", 28000],
        ["P102", 500],
        ["P103", None],
        ["P104", None],
    ]})
    sheet = book.sheets["Data"]
    args = {
        "workbook_id": workbook_id,
        "sheet_name": "Data",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [2],
        "expected_return_headers": ["Unit Price"],
    }

    # 1. Return column shorter than lookup column.
    result = plan_lookup.invoke(args)
    assert result["status"] == "ready", result
    assert (result["start_row"], result["end_row"]) == (2, 5)
    assert result["return_last_rows"] == [3]

    # 2. Return column extends beyond lookup column.
    sheet.range("B7").value = 9000
    result = plan_lookup.invoke(args)
    assert result["status"] == "needs_review", result
    assert result["reason"] == "return_data_beyond_lookup_range"
    assert result["end_row"] == 5
    assert result["return_last_rows"] == [7]
    sheet.range("B7").clear_contents()

    # 3. Lookup column contains no data.
    sheet.range("A2:A5").clear_contents()
    result = plan_lookup.invoke(args)
    assert result["status"] == "error", result
    assert result["reason"] == "no_lookup_data"

    # 4. Last lookup cell contains a formula.
    sheet.range("A2:A4").value = [["P101"], ["P102"], ["P103"]]
    sheet.range("A5").formula = '="P104"'
    result = plan_lookup.invoke(args)
    assert result["status"] == "needs_review", result
    assert result["reason"] == "last_lookup_cell_is_formula"
    assert result["end_row"] == 5
