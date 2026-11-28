
from excella.excel.environment import get_excel_environment
from excella.tools.aggregations import plan_column_aggregation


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

result = plan_column_aggregation.invoke({
    "workbook_id": workbook.id,
    "sheet_name": "Sales_2026",
    "column_index": 5,
    "operation": "SUM",
    "expected_header": "Sales",
})

from pprint import pprint

pprint(result)
