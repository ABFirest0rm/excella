from excella.tools.columns import search_columns
from excella.excel.environment import get_excel_environment


environment = get_excel_environment()

workbook = next(
    wb for wb in environment.workbooks
    if wb.name == "Excella_Test_Workbook.xlsx"
)

tests = [
    ("^Sales$", "single_match"),
    ("Sales", "multiple_matches"),
    ("NonexistentColumn123", "no_match"),
]

for pattern, expected_status in tests:
    result = search_columns.invoke({
        "workbook_id": workbook.id,
        "sheet_name": "Sales_2026",
        "pattern": pattern,
    })

    print(f"\nPattern: {pattern}")
    print(f"Status: {result['status']}")
    print(f"Matches: {result['matches']}")

    assert result["status"] == expected_status, (
        f"Expected {expected_status}, got {result['status']}"
    )

print("\nAll column search tests passed!")
