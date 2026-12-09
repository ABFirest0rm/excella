
import xlwings as xw
from langchain_core.tools import tool


# COUNT counts numeric cells; COUNTA counts non-empty cells.
OPERATIONS = {"SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA"}


def column_letter(index: int) -> str:
    """Convert a 1-based column index into an Excel letter."""
    result = ""

    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result

    return result


def validate_column_header(
    actual_header: str | None,
    expected_header: str,
) -> bool:
    """Check whether the actual column header matches the expected header."""

    if actual_header is None:
        return False

    return (
        str(actual_header).strip().casefold()
        == expected_header.strip().casefold()
    )


@tool
def plan_column_aggregation(
    workbook_id: str,
    sheet_name: str,
    column_index: int,
    operation: str,
    expected_header: str,
) -> dict:
    """Prepare a column aggregation without modifying Excel.

    Finds the last occupied cell in a column. If that cell
    contains a formula, returns recent cells for LLM review.
    Otherwise, proposes an aggregation formula below the data.

    Assumes headers are in row 1 and data starts in row 2.

    Args:
        workbook_id: Workbook identifier from the Excel environment.
        sheet_name: Worksheet containing the column.
        column_index: One-based Excel column index.
        operation: SUM, AVERAGE, MIN, MAX, COUNT (numeric cells),
                   or COUNTA (non-empty cells).
        expected_header: Expected column header obtained from
                         column discovery or working context.
    """

    operation = operation.upper().strip()

    if operation not in OPERATIONS:
        return {"error": f"Unsupported operation: {operation}"}

    if not 1 <= column_index <= 16384:
        return {"error": "Invalid column index."}

    try:
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]

        col = column_letter(column_index)
        header = sheet.cells(1, column_index).value

        if not validate_column_header(header, expected_header):
            return {
                    "status": "header_mismatch",
                    "workbook_id": workbook_id,
                    "sheet_name": sheet_name,
                    "column_index": column_index,
                    "expected_header": expected_header,
                    "actual_header": (
                        str(header) if header is not None else None
                    ),
                    "message": "Resolve the requested column again before proceeding.",
                }

        # Equivalent to Ctrl + Up from the bottom of Excel.
        last_row = sheet.range(
            (sheet.cells.last_cell.row, column_index)
        ).end("up").row

        if last_row < 2:
            return {"error": "Column contains no data rows."}

        last_cell = sheet.cells(last_row, column_index)
        last_formula = last_cell.formula

        # Inspect the last five occupied positions, including blanks.
        first_preview_row = max(2, last_row - 4)

        preview_range = sheet.range(
            (first_preview_row, column_index),
            (last_row, column_index),
        )

        values = preview_range.options(ndim=2).value
        formulas = preview_range.options(ndim=2).formula

        recent_cells = []

        for offset, (value_row, formula_row) in enumerate(
            zip(values, formulas)
        ):
            row = first_preview_row + offset
            formula = formula_row[0]
            value = value_row[0]

            recent_cells.append({
                "cell": f"{col}{row}",
                "value": (
                    value if isinstance(
                        value, (str, int, float, bool, type(None))
                    ) else str(value)
                ),
                "formula": (
                    formula
                    if isinstance(formula, str)
                    and formula.startswith("=")
                    else None
                ),
            })

    except Exception as exc:
        return {"error": f"Excel inspection failed: {exc}"}

    base = {
        "workbook_id": workbook_id,
        "workbook": workbook_name,
        "sheet": sheet_name,
        "column_index": column_index,
        "column": col,
        "header": str(header),
        "operation": operation,
        "last_occupied_row": last_row,
        "last_occupied_cell": f"{col}{last_row}",
        "recent_cells": recent_cells,
    }

    if isinstance(last_formula, str) and last_formula.startswith("="):
        return {
            **base,
            "status": "needs_review",
            "reason": "last_cell_is_formula",
            "message": (
                "The last occupied cell contains a formula. "
                "Review recent cells before deciding whether "
                "to reuse an existing calculation, inspect more "
                "rows, or propose a new aggregation."
            ),
        }

    destination_row = last_row + 1

    if destination_row > 1048576:
        return {"error": "No available row below the data."}

    return {
        **base,
        "status": "ready",
        "proposed_range": f"{col}2:{col}{last_row}",
        "proposed_formula": f"={operation}({col}2:{col}{last_row})",
        "proposed_destination": f"{col}{destination_row}",
        "warning": (
            "This is a preliminary proposal, not a verified "
            "data-region classification. No cells were modified."
        ),
    }
