
from pprint import pprint

from excella.excel.environment import get_excel_environment
from excella.tools.cells import write_cell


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

result = write_cell.invoke({
    "workbook_id": workbook.id,
    "sheet_name": "Sales_2026",
    "cell_address": "E14",
    "value": "=SUM(E2:E13)",
})

pprint(result)
