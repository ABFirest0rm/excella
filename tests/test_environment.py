
from excella.excel.environment import get_excel_environment

env = get_excel_environment()

print("\n=== EXCEL ENVIRONMENT ===")

for workbook in env.workbooks:
    print(f"\nWorkbook: {workbook.name}")
    print(f"  ID: {workbook.id}")
    print(f"  Path: {workbook.path}")
    print(f"  Active sheet: {workbook.active_sheet}")
    print("  Sheets:")

    for sheet in workbook.sheets:
        print(f"    - {sheet.name}")

print(f"\nActive workbook ID: {env.active_workbook_id}")
