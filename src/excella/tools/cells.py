
from datetime import date, datetime

import xlwings as xw
from langchain_core.tools import tool


def get_data_type(value):
    """Classify a value returned by Excel."""
    if value is None:
        return "empty"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, (datetime, date)):
        return "date"
    if isinstance(value, str):
        return "text"
    return "unknown"


@tool
def write_cell(
    workbook_id: str,
    sheet_name: str,
    cell_address: str,
    value: str | int | float | bool,
) -> dict:
    """Write a value or formula into an empty Excel cell.

    Refuses to overwrite an occupied cell.

    Args:
        workbook_id: Workbook ID from the Excel environment.
        sheet_name: Target worksheet.
        cell_address: Single-cell Excel address, e.g. E14.
        value: Number, text, boolean, or Excel formula starting with =.
    """
    if value is None:
        return {"status": "error", "reason": "empty_input"}

    try:
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]
        cell = sheet.range(cell_address)

        # Only allow a single-cell destination.
        if cell.shape != (1, 1):
            return {
                "status": "error",
                "reason": "invalid_cell_address",
            }

        # Check whether the destination is occupied.
        existing_value = cell.value
        existing_formula = cell.formula

        if existing_value is not None or (
            isinstance(existing_formula, str)
            and existing_formula.startswith("=")
            ):
            return {
                "status": "blocked",
                "reason": "cell_occupied",
                "address": cell.address.replace("$", ""),
                "existing_value": existing_value,
                "existing_formula": existing_formula,
            }

        # Write the requested content.
        if isinstance(value, str) and value.startswith("="):
            cell.formula = value
        else:
            cell.value = value

        # Read back the actual Excel content.
        actual_value = cell.value
        actual_formula = cell.formula

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "sheet": sheet_name,
            "address": cell.address.replace("$", ""),
            "value": actual_value,
            "formula": (
                actual_formula
                if isinstance(actual_formula, str)
                and actual_formula.startswith("=")
                else None
            ),
            "data_type": get_data_type(actual_value),
        }

    except Exception as exc:
        return {
            "status": "error",
            "reason": "excel_operation_failed",
            "error": str(exc),
        }
