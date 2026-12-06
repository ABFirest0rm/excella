from pprint import pprint

from excella.excel.environment import get_excel_environment
from excella.tools.lookups import plan_lookup


environment = get_excel_environment()

workbook = next(
    (
        wb for wb in environment.workbooks
        if wb.name == "Excella_Lookup_Sales.xlsx"
    ),
    None,
)

if workbook is None:
    raise RuntimeError("Open Excella_Lookup_Sales.xlsx first.")


result = plan_lookup.invoke({
    "workbook_id": workbook.id,
    "sheet_name": "Product Catalogue",
    "lookup_column_index": 1,
    "expected_lookup_header": "Product ID",
    "return_column_indices": [3],
    "expected_return_headers": ["Unit Price"],
})

pprint(result)

assert result["status"] == "ready", result
assert result["start_row"] == 2, result
assert result["end_row"] == 8, result
assert result["lookup_column_index"] == 1, result
assert result["return_column_indices"] == [3], result

print("\nPASS: Single-column lookup planning")

base_args = {
    "workbook_id": workbook.id,
    "sheet_name": "Product Catalogue",
    "lookup_column_index": 1,
    "expected_lookup_header": "Product ID",
    "return_column_indices": [3],
    "expected_return_headers": ["Unit Price"],
}


# Multiple contiguous return columns

result = plan_lookup.invoke({
    **base_args,
    "return_column_indices": [2, 3, 4],
    "expected_return_headers": [
        "Product Name",
        "Unit Price",
        "Category",
    ],
})

assert result["status"] == "ready", result
assert result["return_column_indices"] == [2, 3, 4], result
assert result["start_row"] == 2, result
assert result["end_row"] == 8, result
assert result["return_last_rows"] == [8, 8, 8], result

print("PASS: Multiple contiguous return columns")


# Invalid arguments

invalid_cases = [
    (
        "Noncontiguous return columns",
        {
            "return_column_indices": [2, 4],
            "expected_return_headers": [
                "Product Name",
                "Category",
            ],
        },
        "noncontiguous_return_columns",
    ),
    (
        "No return columns",
        {
            "return_column_indices": [],
            "expected_return_headers": [],
        },
        "no_return_columns",
    ),
    (
        "Header count mismatch",
        {
            "return_column_indices": [2, 3],
            "expected_return_headers": ["Product Name"],
        },
        "header_count_mismatch",
    ),
    (
        "Invalid lookup column index",
        {"lookup_column_index": 0},
        "invalid_column_index",
    ),
    (
        "Invalid return column index",
        {"return_column_indices": [16385]},
        "invalid_column_index",
    ),
]


for name, overrides, expected_reason in invalid_cases:
    result = plan_lookup.invoke({
        **base_args,
        **overrides,
    })

    assert result["status"] == "error", result
    assert result["reason"] == expected_reason, result

    print(f"PASS: {name}")


# Header mismatches

header_cases = [
    (
        "Incorrect lookup header",
        {"expected_lookup_header": "Employee ID"},
        1,
    ),
    (
        "Incorrect return header",
        {"expected_return_headers": ["Salary"]},
        3,
    ),
]


for name, overrides, expected_column in header_cases:
    result = plan_lookup.invoke({
        **base_args,
        **overrides,
    })

    assert result["status"] == "header_mismatch", result
    assert result["column_index"] == expected_column, result

    print(f"PASS: {name}")

import xlwings as xw


print("\n========== BOUNDARY TESTS ==========")

app = xw.apps.active
temp_book = app.books.add()

try:
    temp_sheet = temp_book.sheets[0]

    boundary_args = {
        "workbook_id": f"{app.pid}:{temp_book.name}",
        "sheet_name": temp_sheet.name,
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [2],
        "expected_return_headers": ["Unit Price"],
    }

    temp_sheet.range("A1:B5").value = [
        ["Product ID", "Unit Price"],
        ["P101", 28000],
        ["P102", 500],
        ["P103", None],
        ["P104", None],
    ]

    # 1. Return column shorter than lookup column

    result = plan_lookup.invoke(boundary_args)

    assert result["status"] == "ready", result
    assert result["start_row"] == 2, result
    assert result["end_row"] == 5, result
    assert result["return_last_rows"] == [3], result

    print("PASS: Shorter return column")


    # 2. Return column extends beyond lookup column

    temp_sheet.range("B7").value = 9000

    result = plan_lookup.invoke(boundary_args)

    assert result["status"] == "needs_review", result
    assert result["reason"] == (
        "return_data_beyond_lookup_range"
    ), result
    assert result["end_row"] == 5, result
    assert result["return_last_rows"] == [7], result

    print("PASS: Longer return column")

    temp_sheet.range("B7").clear_contents()


    # 3. Lookup column contains no data

    temp_sheet.range("A2:A5").clear_contents()

    result = plan_lookup.invoke(boundary_args)

    assert result["status"] == "error", result
    assert result["reason"] == "no_lookup_data", result

    print("PASS: Empty lookup column")


    # 4. Last lookup cell contains a formula

    temp_sheet.range("A2:A4").value = [
        ["P101"],
        ["P102"],
        ["P103"],
    ]

    temp_sheet.range("A5").formula = '="P104"'

    result = plan_lookup.invoke(boundary_args)

    assert result["status"] == "needs_review", result
    assert result["reason"] == (
        "last_lookup_cell_is_formula"
    ), result
    assert result["end_row"] == 5, result

    print("PASS: Formula in last lookup cell")

finally:
    temp_book.close()


print("\nAll lookup planner tests passed.")