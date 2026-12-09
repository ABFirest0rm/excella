"""Unit tests: grouping return columns and labelling lookup results (pure)."""

import pytest

from excella.excel.lookup_results import (
    GroupResult,
    group_contiguous_columns,
    merge_lookup_results,
)


NA = {
    "status": "error",
    "reason": "excel_error",
    "excel_error": "#N/A",
    "error_code": 2042,
    "com_error_code": -2146826246,
}
DIV0 = {
    "status": "error",
    "reason": "excel_error",
    "excel_error": "#DIV/0!",
    "error_code": 2007,
    "com_error_code": -2146826281,
}


def scalar(value, data_type):
    return {"status": "success", "value": value, "data_type": data_type}


def array(*row, errors=None):
    result = {
        "status": "success",
        "data_type": "array",
        "rows": 1,
        "columns": len(row),
        "has_errors": bool(errors),
        "value": [list(row)],
    }
    if errors:
        result["cell_errors"] = errors
    return result


def group(columns, result):
    first, last = columns[0], columns[-1]
    return GroupResult(
        columns=columns,
        formula=f"=XLOOKUP(cols {first}-{last})",
        return_array=f"R{first}:R{last}",
        result=result,
    )


@pytest.mark.parametrize(
    "columns, expected",
    [
        ([3], [[3]]),
        ([2, 3, 4], [[2, 3, 4]]),
        ([2, 4], [[2], [4]]),
        ([4, 2, 3], [[4], [2, 3]]),
        ([3, 2], [[3], [2]]),
        ([1, 2, 5, 6, 9], [[1, 2], [5, 6], [9]]),
    ],
)
def test_group_contiguous_columns_preserves_order(columns, expected):
    assert group_contiguous_columns(columns) == expected


# -- single group (contiguous request): previous contract preserved -----------

def test_single_scalar_result_unchanged_plus_fields():
    merged = merge_lookup_results(
        ["Unit Price"], [3], [group([3], scalar(28000.0, "number"))]
    )

    assert merged["status"] == "success"
    assert merged["value"] == 28000.0
    assert merged["data_type"] == "number"
    assert merged["formula"] == "=XLOOKUP(cols 3-3)"
    assert merged["return_array"] == "R3:R3"
    assert merged["fields"] == [
        {
            "header": "Unit Price",
            "column_index": 3,
            "column": "C",
            "value": 28000.0,
            "data_type": "number",
        }
    ]


def test_contiguous_array_with_blank_is_labelled():
    merged = merge_lookup_results(
        ["Product Name", "Unit Price", "Category"],
        [2, 3, 4],
        [group([2, 3, 4], array("Webcam", None, "Accessories"))],
    )

    # Previous array contract is unchanged...
    assert merged["value"] == [["Webcam", None, "Accessories"]]
    assert merged["has_errors"] is False
    # ...and every value is now labelled and typed.
    assert [(f["header"], f["column"], f["value"], f["data_type"]) for f in merged["fields"]] == [
        ("Product Name", "B", "Webcam", "text"),
        ("Unit Price", "C", None, "blank"),
        ("Category", "D", "Accessories", "text"),
    ]


def test_contiguous_array_with_error_cell_labelled_as_error():
    error_cell = {"type": "error", **DIV0}
    merged = merge_lookup_results(
        ["Name", "Price", "Category"],
        [2, 3, 4],
        [group([2, 3, 4], array("Laptop", error_cell, "Computers",
                                errors=[{"row_offset": 0, "column_offset": 1, **DIV0}]))],
    )

    assert merged["has_errors"] is True
    price = merged["fields"][1]
    assert price["data_type"] == "error"
    assert price["excel_error"] == "#DIV/0!"
    assert price["value"] is None


def test_single_group_error_returned_without_fields():
    merged = merge_lookup_results(["Unit Price"], [3], [group([3], NA)])

    assert merged["status"] == "error"
    assert merged["excel_error"] == "#N/A"
    assert "fields" not in merged
    assert merged["formula"] == "=XLOOKUP(cols 3-3)"


def test_multi_column_scalar_fallback_is_broadcast_to_fields():
    # XLOOKUP returns its if_not_found value as one value, whatever the width.
    merged = merge_lookup_results(
        ["Product Name", "Unit Price", "Category"],
        [2, 3, 4],
        [group([2, 3, 4], scalar("Not Found", "text"))],
    )

    assert merged["value"] == "Not Found"  # previous contract
    assert [f["value"] for f in merged["fields"]] == ["Not Found"] * 3
    assert {f["data_type"] for f in merged["fields"]} == {"text"}


def test_duplicate_headers_stay_distinguishable():
    merged = merge_lookup_results(
        ["Amount", "Amount"],
        [3, 4],
        [group([3, 4], array(10, 20))],
    )

    assert [(f["header"], f["column"], f["value"]) for f in merged["fields"]] == [
        ("Amount", "C", 10),
        ("Amount", "D", 20),
    ]


# -- several groups (noncontiguous / reordered request) -------------------------

def test_noncontiguous_groups_merge_in_requested_order():
    merged = merge_lookup_results(
        ["Category", "Product Name"],
        [4, 2],
        [
            group([4], scalar("Accessories", "text")),
            group([2], scalar("Mouse", "text")),
        ],
    )

    assert merged["status"] == "success"
    assert merged["data_type"] == "array"
    assert merged["rows"] == 1
    assert merged["columns"] == 2
    assert merged["value"] == [["Accessories", "Mouse"]]
    assert merged["has_errors"] is False
    assert merged["formulas"] == ["=XLOOKUP(cols 4-4)", "=XLOOKUP(cols 2-2)"]
    assert merged["return_arrays"] == ["R4:R4", "R2:R2"]
    assert "formula" not in merged
    assert [(f["header"], f["column"]) for f in merged["fields"]] == [
        ("Category", "D"),
        ("Product Name", "B"),
    ]


def test_mixed_width_groups_with_blank():
    merged = merge_lookup_results(
        ["Product Name", "Unit Price", "Category", "Notes"],
        [2, 3, 5, 6],
        [
            group([2, 3], array("Webcam", None)),
            group([5, 6], array("Accessories", "")),
        ],
    )

    assert merged["value"] == [["Webcam", None, "Accessories", ""]]
    assert [f["data_type"] for f in merged["fields"]] == ["text", "blank", "text", "text"]


def test_identical_errors_in_every_group_reported_once():
    merged = merge_lookup_results(
        ["Product Name", "Category"],
        [2, 4],
        [group([2], NA), group([4], NA)],
    )

    assert merged["status"] == "error"
    assert merged["excel_error"] == "#N/A"
    assert merged["formulas"] == ["=XLOOKUP(cols 2-2)", "=XLOOKUP(cols 4-4)"]
    assert "fields" not in merged


def test_error_in_one_group_keeps_valid_values():
    merged = merge_lookup_results(
        ["Product Name", "Unit Price"],
        [2, 4],
        [group([2], scalar("Laptop", "text")), group([4], DIV0)],
    )

    assert merged["status"] == "success"
    assert merged["has_errors"] is True
    assert merged["fields"][0]["value"] == "Laptop"
    assert merged["fields"][1]["data_type"] == "error"
    assert merged["fields"][1]["excel_error"] == "#DIV/0!"
    assert merged["cell_errors"] == [
        {"row_offset": 0, "column_offset": 1, **DIV0}
    ]


def test_different_errors_in_every_group_are_reported_per_field():
    merged = merge_lookup_results(
        ["A", "B"], [2, 4], [group([2], NA), group([4], DIV0)]
    )

    assert merged["status"] == "success"
    assert [f["excel_error"] for f in merged["fields"]] == ["#N/A", "#DIV/0!"]


def test_system_failure_in_any_group_is_returned():
    failure = {"status": "error", "reason": "evaluation_failed", "message": "boom"}
    merged = merge_lookup_results(
        ["A", "B"], [2, 4], [group([2], scalar(1, "number")), group([4], failure)]
    )

    assert merged["reason"] == "evaluation_failed"
    assert merged["formulas"] == ["=XLOOKUP(cols 2-2)", "=XLOOKUP(cols 4-4)"]


def test_unexpected_shape_is_reported_not_guessed():
    two_rows = {
        "status": "success",
        "data_type": "array",
        "rows": 2,
        "columns": 1,
        "has_errors": False,
        "value": [[1], [2]],
    }
    merged = merge_lookup_results(
        ["A", "B"], [2, 4], [group([2], two_rows), group([4], scalar(1, "number"))]
    )

    assert merged["status"] == "error"
    assert merged["reason"] == "unexpected_result_shape"
