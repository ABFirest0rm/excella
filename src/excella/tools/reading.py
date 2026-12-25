"""Read a few cells. Never modifies the workbook."""

from datetime import date, datetime

import xlwings as xw
from langchain_core.tools import tool

from excella.excel.errors import EXCEL_ERROR_LABELS, decode_excel_error

# Keeps tool results small and limits how much workbook content is sent.
MAX_READ_CELLS = 100
MAX_TEXT_LENGTH = 500


def _shorten(text: str) -> str:
    if len(text) <= MAX_TEXT_LENGTH:
        return text

    return text[:MAX_TEXT_LENGTH] + "..."


def _describe(cell) -> dict | None:
    """One cell's value and formula, or None if it is empty."""

    formula = cell.formula
    error = decode_excel_error(cell.api.Value2)
    value = EXCEL_ERROR_LABELS[error] if error else cell.value

    if value is None and formula in (None, ""):
        return None

    if isinstance(value, (date, datetime)):
        value = value.isoformat()
    elif isinstance(value, str):
        value = _shorten(value)

    found = {"address": cell.address.replace("$", ""), "value": value}

    if isinstance(formula, str) and formula.startswith("="):
        found["formula"] = _shorten(formula)

    return found


@tool
def read_cells(workbook_id: str, sheet_name: str, address: str) -> dict:
    """Read the values and formulas of one cell or a small range.

    Read-only. Use it to see what a cell contains. Only non-empty cells are
    returned; any other cell in the range is empty.

    Args:
        workbook_id: Workbook ID from the Excel environment.
        sheet_name: Worksheet to read.
        address: A cell or range, e.g. F2 or A1:D10. At most 100 cells.
    """

    try:
        pid, workbook_name = workbook_id.split(":", 1)
        sheet = xw.apps[int(pid)].books[workbook_name].sheets[sheet_name]
        target = sheet.range(address)

        if target.api.Areas.Count != 1:
            return {"status": "error", "reason": "one_range_only"}

        if target.count > MAX_READ_CELLS:
            return {
                "status": "error",
                "reason": "range_too_large",
                "max_cells": MAX_READ_CELLS,
            }

        cells = [_describe(cell) for cell in target]

        return {
            "status": "success",
            "sheet": sheet.name,
            "address": target.address.replace("$", ""),
            "cells": [cell for cell in cells if cell is not None],
        }

    except Exception as exc:  # noqa: BLE001 - reported to the model
        return {
            "status": "error",
            "reason": "excel_read_failed",
            "message": str(exc),
        }
