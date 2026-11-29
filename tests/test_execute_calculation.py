from pprint import pprint

from excella.excel.environment import get_excel_environment
from excella.tools.aggregations import plan_column_aggregation
from excella.tools.calculations import execute_calculation


environment = get_excel_environment()

workbook = next(
    (
        wb for wb in environment.workbooks
        if wb.name == "Excella_Test_Workbook.xlsx"
    ),
    None,
)

if workbook is None:
    raise RuntimeError("Open Excella_Test_Workbook.xlsx first.")


# Step 1: Plan the calculation
plan = plan_column_aggregation.invoke({
    "workbook_id": workbook.id,
    "sheet_name": "Sales_2026",
    "column_index": 5,
    "operation": "SUM",
    "expected_header": "Sales",
})

print("\n--- AGGREGATION PLAN ---")
pprint(plan)


# Step 2: Check whether the plan is ready
if plan.get("status") != "ready":
    raise RuntimeError("Aggregation plan requires review.")


# Step 3: Execute the planned calculation
result = execute_calculation.invoke({
    "workbook_id": plan["workbook_id"],
    "sheet_name": plan["sheet"],
    "formula": plan["proposed_formula"],
    "expected_header": plan["header"],
})

print("\n--- CALCULATION RESULT ---")
pprint(result)

test_cases = [
    ("AVERAGE", "=AVERAGE(E2:E13)", "Sales", "success"),
    ("MIN", "=MIN(E2:E13)", "Sales", "success"),
    ("MAX", "=MAX(E2:E13)", "Sales", "success"),
    ("COUNT", "=COUNT(E2:E13)", "Sales", "success"),

    ("Wrong header", "=SUM(E2:E13)", "Profit", "header_mismatch"),
    ("Multiple columns", "=SUM(E2:F13)", "Sales", "error"),
    ("Invalid range", "=SUM(E13:E2)", "Sales", "error"),
    ("Header included", "=SUM(E1:E13)", "Sales", "error"),
    ("Unsupported function", "=SQRT(E2:E13)", "Sales", "error"),
    ("Invalid syntax", "=2+*3", "Sales", "error"),
]


print("\n--- VALIDATION TESTS ---")

for name, formula, header, expected_status in test_cases:

    result = execute_calculation.invoke({
        "workbook_id": workbook.id,
        "sheet_name": "Sales_2026",
        "formula": formula,
        "expected_header": header,
    })

    print(f"\nTest: {name}")
    pprint(result)

    assert result["status"] == expected_status, (
        f"Expected {expected_status}, got {result['status']}"
    )

    print("PASS")

print("\nAll validation tests passed.")