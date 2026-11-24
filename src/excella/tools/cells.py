
from datetime import date, datetime

import xlwings as xw
from langchain_core.tools import tool
from langgraph.types import interrupt
from langgraph.errors import GraphInterrupt
from langgraph.func import task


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


@task
def inspect_cell(
    workbook_id: str,
    sheet_name: str,
    cell_address: str,
) -> dict:

    print("EXECUTING CELL INSPECTION")

    pid, workbook_name = workbook_id.split(":", 1)

    app = xw.apps[int(pid)]
    workbook = app.books[workbook_name]
    sheet = workbook.sheets[sheet_name]
    cell = sheet.range(cell_address)

    return {
        "existing_value": cell.value,
        "existing_formula": cell.formula,
    }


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

        original = inspect_cell(
             workbook_id,
             sheet_name,
             cell_address,
             ).result()

        existing_value = original["existing_value"]
        existing_formula = original["existing_formula"]

        print("ORIGINAL VALUE:", existing_value)
        print("LIVE VALUE:", cell.value)

        # Determine the actual content stored in the cell.
        has_formula = (
            isinstance(existing_formula, str)
            and existing_formula.startswith("=")
        )

        existing_content = (
            existing_formula if has_formula else existing_value
        )

        # Early exit if the requested content already exists.
        if (
            value == existing_content
            and get_data_type(value) == get_data_type(existing_content)
            and cell.value == existing_value
            and cell.formula == existing_formula
        ):
            return {
                "status": "unchanged",
                "reason": "identical_content",
                "workbook_id": workbook_id,
                "sheet": sheet_name,
                "address": cell.address.replace("$", ""),
                "value": existing_value,
                "formula": existing_formula if has_formula else None,
                "data_type": get_data_type(existing_value),
            }

        # Request approval if the original cell was occupied.
        if existing_value is not None or (
            isinstance(existing_formula, str)
            and existing_formula.startswith("=")
            ):
            print("ABOUT TO INTERRUPT")
            decision = interrupt({
                "type": "overwrite_approval",
                "workbook_id": workbook_id,
                "sheet_name": sheet_name,
                "address": cell.address.replace("$", ""),
                "existing_value": existing_value,
                "existing_formula": existing_formula,
                "proposed_value": value,
                })

            print("INTERRUPT BLOCK PASSED")
            if decision is not True:
                return {
                    "status": "cancelled",
                    "reason": "overwrite_rejected",
                    }

        # TODO (post-V1):
        # If the cell changed during approval but its current
        # content matches the requested content, consider
        # returning "unchanged" instead of "cancelled".
        # Preserve formula/value distinctions and user rejection.

        # Verify that the cell has not changed since inspection.
        if (
            cell.value != existing_value
            or cell.formula != existing_formula
            ):
            return {
                "status": "cancelled",
                "reason": "cell_content_changed",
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

    except GraphInterrupt:
        raise

    except Exception as exc:
        return {
            "status": "error",
            "reason": "excel_operation_failed",
            "error": str(exc),
        }
