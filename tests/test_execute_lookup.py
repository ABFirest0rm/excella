from pprint import pprint

from excella.excel.environment import get_excel_environment
from excella.tools.lookups import plan_lookup, execute_lookup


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


plan = plan_lookup.invoke({
    "workbook_id": workbook.id,
    "sheet_name": "Product Catalogue",
    "lookup_column_index": 1,
    "expected_lookup_header": "Product ID",
    "return_column_indices": [3],
    "expected_return_headers": ["Unit Price"],
})

assert plan["status"] == "ready", plan


result = execute_lookup.invoke({
    "plan": plan,
    "lookup_value": "P101",
    "execution_workbook_id": workbook.id,
    "execution_sheet_name": "Product Catalogue",
})

pprint(result)

assert result["status"] == "success", result
assert result["data_type"] == "number", result
assert result["value"] == 28000.0, result
assert result["lookup_array"] == "$A$2:$A$8", result
assert result["return_array"] == "$C$2:$C$8", result

assert result["formula"] == (
    '=XLOOKUP("P101",$A$2:$A$8,$C$2:$C$8,,0,1)'
), result

print("\nPASS: Same-sheet literal lookup")

base_args = {
    "plan": plan,
    "lookup_value": "P101",
    "execution_workbook_id": workbook.id,
    "execution_sheet_name": "Product Catalogue",
}


# 1. Cross-sheet lookup

result = execute_lookup.invoke({
    **base_args,
    "execution_sheet_name": "Sales",
})

assert result["status"] == "success", result
assert result["value"] == 28000.0, result

assert result["lookup_array"] == (
    "'Product Catalogue'!$A$2:$A$8"
), result

assert result["return_array"] == (
    "'Product Catalogue'!$C$2:$C$8"
), result

print("PASS: Cross-sheet lookup")


# 2. Multiple return columns

multi_plan = plan_lookup.invoke({
    "workbook_id": workbook.id,
    "sheet_name": "Product Catalogue",
    "lookup_column_index": 1,
    "expected_lookup_header": "Product ID",
    "return_column_indices": [2, 3, 4],
    "expected_return_headers": [
        "Product Name",
        "Unit Price",
        "Category",
    ],
})

assert multi_plan["status"] == "ready", multi_plan

result = execute_lookup.invoke({
    **base_args,
    "plan": multi_plan,
})

assert result["status"] == "success", result
assert result["data_type"] == "array", result
assert result["rows"] == 1, result
assert result["columns"] == 3, result
assert result["has_errors"] is False, result

assert result["value"] == [
    ["Laptop", 28000.0, "Computers"]
], result

print("PASS: Multiple return columns")


# 3. Missing lookup key

result = execute_lookup.invoke({
    **base_args,
    "lookup_value": "P999",
})

assert result["status"] == "error", result
assert result["excel_error"] == "#N/A", result

print("PASS: Missing lookup key")


# 4. Custom fallback

result = execute_lookup.invoke({
    **base_args,
    "lookup_value": "P999",
    "if_not_found": "Not Found",
})

assert result["status"] == "success", result
assert result["value"] == "Not Found", result

print("PASS: Custom fallback")


# 5. Lookup returning blank

result = execute_lookup.invoke({
    **base_args,
    "lookup_value": "P106",
})

assert result["status"] == "success", result
assert result["data_type"] == "blank", result
assert result["value"] is None, result

print("PASS: Lookup returning blank")


# 6. Plan not ready

result = execute_lookup.invoke({
    **base_args,
    "plan": {
        **plan,
        "status": "needs_review",
    },
})

assert result["status"] == "error", result
assert result["reason"] == "plan_not_ready", result

print("PASS: Plan not ready")


# 7. Stale plan

result = execute_lookup.invoke({
    **base_args,
    "plan": {
        **plan,
        "end_row": 7,
    },
})

assert result["status"] == "error", result
assert result["reason"] == "stale_plan", result
assert result["current_plan"]["end_row"] == 8, result

print("PASS: Stale plan")


print("\nAll initial lookup execution tests passed.")

import xlwings as xw


print("\n========== EXTENDED EXECUTION TESTS ==========")


# 1. Cross-workbook lookup

source_pid = int(workbook.id.split(":", 1)[0])
app = xw.apps[source_pid]

hr_book = app.books["Excella_Lookup_HR.xlsx"]
hr_workbook_id = f"{app.pid}:{hr_book.name}"

hr_plan = plan_lookup.invoke({
    "workbook_id": hr_workbook_id,
    "sheet_name": "Employee's Master",
    "lookup_column_index": 2,
    "expected_lookup_header": "Employee ID",
    "return_column_indices": [1],
    "expected_return_headers": ["Employee Name"],
})

assert hr_plan["status"] == "ready", hr_plan

hr_args = {
    "plan": hr_plan,
    "lookup_value": 201,
    "execution_workbook_id": workbook.id,
    "execution_sheet_name": "Sales",
}

result = execute_lookup.invoke(hr_args)

assert result["status"] == "success", result
assert result["value"] == "Anita Rao", result

assert result["lookup_array"] == (
    "'[Excella_Lookup_HR.xlsx]Employee''s Master'!$B$2:$B$7"
), result

assert result["return_array"] == (
    "'[Excella_Lookup_HR.xlsx]Employee''s Master'!$A$2:$A$7"
), result

print("PASS: Cross-workbook numeric lookup")


# 2. Numeric versus text lookup values

result = execute_lookup.invoke({
    **hr_args,
    "lookup_value": "201",
})

assert result["status"] == "success", result
assert result["value"] == "Text ID employee", result

print("PASS: Numeric and text keys remain distinct")


# 3. Multi-column lookup containing a blank

result = execute_lookup.invoke({
    **base_args,
    "plan": multi_plan,
    "lookup_value": "P106",
})

assert result["status"] == "success", result
assert result["data_type"] == "array", result
assert result["has_errors"] is False, result
assert result["rows"] == 1, result
assert result["columns"] == 3, result

assert result["value"] == [
    ["Webcam", None, "Accessories"]
], result

print("PASS: Multi-column lookup containing blank")


# 4. Multi-column lookup with missing key

result = execute_lookup.invoke({
    **base_args,
    "plan": multi_plan,
    "lookup_value": "P999",
})

assert result["status"] == "error", result
assert result["excel_error"] == "#N/A", result

print("PASS: Multi-column missing key")


# 5. Multi-column lookup with scalar fallback

result = execute_lookup.invoke({
    **base_args,
    "plan": multi_plan,
    "lookup_value": "P999",
    "if_not_found": "Not Found",
})

assert result["status"] == "success", result
assert result["value"] == "Not Found", result

print("PASS: Multi-column scalar fallback")


# 6. Fallback literal types

fallback_cases = [
    (0, "number"),
    (False, "boolean"),
    ("", "text"),
]

for fallback, expected_type in fallback_cases:
    result = execute_lookup.invoke({
        **base_args,
        "lookup_value": "P999",
        "if_not_found": fallback,
    })

    assert result["status"] == "success", result
    assert result["value"] == fallback, result
    assert result["data_type"] == expected_type, result

    print(f"PASS: Fallback {fallback!r}")


# 7. Duplicate keys — first-match behavior

result = execute_lookup.invoke({
    **base_args,
    "lookup_value": "P102",
})

assert result["status"] == "success", result
assert result["value"] == 500.0, result

print("PASS: Duplicate key first-match behavior")


# 8. Invalid execution worksheet

result = execute_lookup.invoke({
    **base_args,
    "execution_sheet_name": "Nonexistent_Sheet",
})

assert result["status"] == "error", result
assert result["reason"] == "lookup_execution_failed", result

print("PASS: Invalid execution worksheet")


# 9. Cross-instance execution rejection
# Simulate a different process ID without starting Excel again.

result = execute_lookup.invoke({
    **base_args,
    "execution_workbook_id": (
        f"{app.pid + 1}:Excella_Lookup_Sales.xlsx"
    ),
})

assert result["status"] == "error", result
assert result["reason"] == (
    "cross_instance_lookup_not_supported"
), result

print("PASS: Cross-instance execution rejected")


# 10. Malformed plan

result = execute_lookup.invoke({
    **base_args,
    "plan": {"status": "ready"},
})

assert result["status"] == "error", result
assert result["reason"] == "lookup_execution_failed", result

print("PASS: Malformed plan rejected")


# 11. Invalid execution workbook

result = execute_lookup.invoke({
    **base_args,
    "execution_workbook_id": (
        f"{app.pid}:Nonexistent_Workbook.xlsx"
    ),
})

assert result["status"] == "error", result
assert result["reason"] == "lookup_execution_failed", result

print("PASS: Invalid execution workbook")


print("\n========== LIVE MUTATION TESTS ==========")


# Temporary workbook for actual spreadsheet changes

temp_book = app.books.add()

try:
    temp_sheet = temp_book.sheets[0]
    temp_id = f"{app.pid}:{temp_book.name}"

    temp_sheet.range("A1:D4").value = [
        ["Product ID", "Name", "Price", "Category"],
        ["P101", "Laptop", 28000, "Computers"],
        ["P102", "Mouse", 500, "Accessories"],
        ["P103", "Keyboard", 1250, "Accessories"],
    ]

    temp_plan_args = {
        "workbook_id": temp_id,
        "sheet_name": temp_sheet.name,
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [3],
        "expected_return_headers": ["Price"],
    }

    temp_plan = plan_lookup.invoke(temp_plan_args)

    assert temp_plan["status"] == "ready", temp_plan

    temp_args = {
        "plan": temp_plan,
        "lookup_value": "P101",
        "execution_workbook_id": temp_id,
        "execution_sheet_name": temp_sheet.name,
    }


    # 12. Actual cell value change

    temp_sheet.range("C2").value = 30000

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "success", result
    assert result["value"] == 30000.0, result

    print("PASS: Live value change")

    temp_sheet.range("C2").value = 28000


    # 13. Actual lookup header change

    temp_sheet.range("A1").value = "Item ID"

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "header_mismatch", result
    assert result["column_index"] == 1, result

    print("PASS: Live lookup header change")

    temp_sheet.range("A1").value = "Product ID"


    # 14. Actual return header change

    temp_sheet.range("C1").value = "Cost"

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "header_mismatch", result
    assert result["column_index"] == 3, result

    print("PASS: Live return header change")

    temp_sheet.range("C1").value = "Price"


    # 15. Actual data expansion

    temp_sheet.range("A5:D5").value = [
        ["P104", "Monitor", 12000, "Displays"]
    ]

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "error", result
    assert result["reason"] == "stale_plan", result
    assert result["current_plan"]["end_row"] == 5, result

    print("PASS: Live data expansion")

    temp_sheet.range("A5:D5").clear_contents()


    # 16. Actual data contraction

    temp_sheet.range("A4:D4").clear_contents()

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "error", result
    assert result["reason"] == "stale_plan", result
    assert result["current_plan"]["end_row"] == 3, result

    print("PASS: Live data contraction")

    temp_sheet.range("A4:D4").value = [
        ["P103", "Keyboard", 1250, "Accessories"]
    ]


    # 17. Source develops suspicious boundaries

    temp_sheet.range("C6").value = 5000

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "needs_review", result
    assert result["reason"] == (
        "return_data_beyond_lookup_range"
    ), result

    print("PASS: Live suspicious boundary")

    temp_sheet.range("C6").clear_contents()


    # 18. Actual source Excel error

    temp_sheet.range("C2").formula = "=1/0"

    result = execute_lookup.invoke(temp_args)

    assert result["status"] == "error", result
    assert result["reason"] == "excel_error", result
    assert result["excel_error"] == "#DIV/0!", result

    print("PASS: Source Excel error propagation")


    # 19. Multiple-column lookup containing an error

    temp_multi_plan = plan_lookup.invoke({
        **temp_plan_args,
        "return_column_indices": [2, 3, 4],
        "expected_return_headers": [
            "Name", "Price", "Category"
        ],
    })

    assert temp_multi_plan["status"] == "ready", temp_multi_plan

    result = execute_lookup.invoke({
        **temp_args,
        "plan": temp_multi_plan,
    })

    assert result["status"] == "success", result
    assert result["data_type"] == "array", result
    assert result["has_errors"] is True, result
    assert result["rows"] == 1, result
    assert result["columns"] == 3, result

    assert result["value"][0][0] == "Laptop", result
    assert result["value"][0][2] == "Computers", result

    assert len(result["cell_errors"]) == 1, result

    error = result["cell_errors"][0]

    assert error["row_offset"] == 0, result
    assert error["column_offset"] == 1, result
    assert error["excel_error"] == "#DIV/0!", result

    print("PASS: Multiple-column lookup containing error")


finally:
    temp_book.close()


# 20. Source workbook closed after planning

result = execute_lookup.invoke(temp_args)

assert result["status"] == "error", result
assert result["reason"] == "excel_inspection_failed", result

print("PASS: Source workbook closed")


print("\nAll extended lookup execution tests passed.")