import re

import xlwings as xw
from langchain_core.tools import tool

from excella.excel.evaluation import evaluate_formula
from excella.tools.aggregations import (
    OPERATIONS,
    validate_column_header,
)


@tool
def execute_calculation(
    workbook_id: str,
    sheet_name: str,
    formula: str,
    expected_header: str,
) -> dict:
    """Execute a supported Excel aggregation without modifying cells.

    Args:
        workbook_id: Workbook identifier from Excel discovery.
        sheet_name: Worksheet containing the data.
        formula: Aggregation formula obtained from the planner.
        expected_header: Expected header of the target column.
    """

    formula = formula.strip().upper()

    match = re.fullmatch(
        r"=([A-Z]+)\(([A-Z]{1,3})([1-9][0-9]*):"
        r"([A-Z]{1,3})([1-9][0-9]*)\)",
        formula,
    )

    if match is None:
        return {
            "status": "error",
            "reason": "unsupported_formula",
        }

    operation, start_col, start_row, end_col, end_row = (
        match.groups()
    )

    if operation not in OPERATIONS:
        return {
            "status": "error",
            "reason": "unsupported_operation",
        }

    if (
        start_col != end_col
        or not 2 <= int(start_row) <= int(end_row) <= 1048576
    ):
        return {
            "status": "error",
            "reason": "invalid_range",
        }

    try:
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]

        column_index = sheet.range(f"{start_col}1").column
        header = sheet.cells(1, column_index).value

        if not validate_column_header(header, expected_header):
            return {
                "status": "header_mismatch",
                "expected_header": expected_header,
                "actual_header": str(header),
                "message": "Resolve the column again.",
            }

        result = evaluate_formula(sheet, formula, allow_arrays=False,)

        return {
            **result,
            "formula": formula,
            "workbook_id": workbook_id,
            "sheet": sheet_name,
            "range": f"{start_col}{start_row}:{end_col}{end_row}",
        }

    except Exception as exc:
        return {
            "status": "error",
            "reason": "execution_failed",
            "message": str(exc),
        }