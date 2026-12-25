import logging
from collections.abc import Callable
from datetime import date, datetime

import xlwings as xw
from langchain_core.tools import tool
from langgraph.types import interrupt
from langgraph.errors import GraphInterrupt
from langgraph.func import task

from excella.excel.cell_snapshot import ignored_write_reason, single_cell_writes
from excella.excel.undo_actions import record_cell_write, record_column_fill

logger = logging.getLogger(__name__)

MAX_WRITE_CELLS = 10_000

# Sent with cancelled results so the user's decision is never confused with
# stale data or a failure.
DECLINED_MESSAGE = (
    "The user declined this operation. No changes were made. "
    "Do not retry or replan it."
)
CHANGED_MESSAGE = (
    "The workbook changed while approval was pending, so nothing was "
    "changed. The user did not decline."
)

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

    logger.debug("Executing cell inspection")

    pid, workbook_name = workbook_id.split(":", 1)

    app = xw.apps[int(pid)]
    workbook = app.books[workbook_name]
    sheet = workbook.sheets[sheet_name]
    cell = sheet.range(cell_address)

    # Only allow a single-cell destination.
    if cell.shape != (1, 1):
        return {"single_cell": False}

    return {
        "single_cell": True,
        "address": cell.address.replace("$", ""),
        "existing_value": cell.value,
        "existing_formula": cell.formula,
        "ignored_reason": ignored_write_reason(cell),
    }

@task
def inspect_range(
    workbook_id: str,
    sheet_name: str,
    key_column_index: int,
    output_columns: int,
) -> dict:
    """Find and inspect an empty rectangular append destination.

    Placement is determined using the first two worksheet rows.
    Height is determined by the destination lookup key column.
    """

    pid, workbook_name = workbook_id.split(":", 1)

    app = xw.apps[int(pid)]
    workbook = app.books[workbook_name]
    sheet = workbook.sheets[sheet_name]

    counta = app.api.WorksheetFunction.CountA

    max_row = sheet.cells.last_cell.row
    max_column = sheet.cells.last_cell.column

    if not 1 <= key_column_index <= max_column:
        return {
            "status": "error",
            "reason": "invalid_column_index",
        }

    if output_columns < 1:
        return {
            "status": "error",
            "reason": "invalid_output_width",
        }

    if sheet.api.FilterMode:
        return {
            "status": "error",
            "reason": "filtered_sheet_not_supported",
        }

    # 1. Find the rightmost occupied column in rows 1 and 2.
    last_columns = []

    for row in (1, 2):
        row_range = sheet.range(
            (row, 1),
            (row, max_column),
        )

        if counta(row_range.api) == 0:
            last_columns.append(0)
            continue

        rightmost_cell = sheet.cells(row, max_column)

        if counta(rightmost_cell.api) > 0:
            last_columns.append(max_column)
        else:
            last_columns.append(
                rightmost_cell.end("left").column
            )

    last_occupied_column = max(last_columns)

    # 2. Determine the destination key column's last row.
    bottom_cell = sheet.cells(max_row, key_column_index)

    if counta(bottom_cell.api) > 0:
        key_last_row = max_row
    else:
        key_last_row = bottom_cell.end("up").row

    if key_last_row < 2:
        return {
            "status": "error",
            "reason": "no_lookup_data",
        }

    # 3. Calculate the destination rectangle.
    start_column = last_occupied_column + 1
    end_column = start_column + output_columns - 1

    if end_column > max_column:
        return {
            "status": "error",
            "reason": "destination_exceeds_excel_bounds",
        }

    cell_count = key_last_row * output_columns

    if cell_count > MAX_WRITE_CELLS:
        return {
            "status": "error",
            "reason": "range_too_large",
            "cell_count": cell_count,
            "max_cells": MAX_WRITE_CELLS,
        }

    target = sheet.range(
        (1, start_column),
        (key_last_row, end_column),
    )

    # 4. Inspect the proposed destination.
    if counta(target.api) > 0:
        return {
            "status": "error",
            "reason": "destination_occupied",
            "address": target.address,
        }

    if target.api.MergeCells is not False:
        return {
            "status": "error",
            "reason": "merged_cells_not_supported",
        }

    if target.api.HasSpill is not False:
        return {
            "status": "error",
            "reason": "spill_range_not_supported",
        }

    if sheet.api.ProtectContents:
        return {
            "status": "error",
            "reason": "protected_sheet",
        }

    if sheet.api.ListObjects.Count > 0:
        return {
            "status": "error",
            "reason": "table_sheet_not_supported",
        }

    # 5. Return the destination snapshot.
    return {
        "status": "success",
        "address": target.address,
        "shape": target.shape,
        "cell_count": cell_count,
        "start_column": start_column,
        "end_column": end_column,
        "end_row": key_last_row,
    }

def fill_column_range(
    workbook_id: str,
    sheet_name: str,
    key_column_index: int,
    headers: list[str],
    formulas: list[str],
    revalidate: Callable[[], dict | None] | None = None,
    sources: dict | None = None,
) -> dict:
    """Append headers and independent scalar formula columns.

    Each formula is the A1-style seed formula for row 2.
    Requires one approval for the complete rectangle.

    ``revalidate`` rechecks the caller's live inputs. It runs only after the
    user approves and returns an error result if they changed.
    ``sources`` names the columns being read, for the approval preview.
    """

    if not formulas:
        return {
            "status": "error",
            "reason": "no_formulas",
        }

    if len(headers) != len(formulas):
        return {
            "status": "error",
            "reason": "header_count_mismatch",
        }

    headers = [header.strip() for header in headers]

    if any(not header for header in headers):
        return {
            "status": "error",
            "reason": "invalid_header",
        }

    if len(set(h.casefold() for h in headers)) != len(headers):
        return {
            "status": "error",
            "reason": "duplicate_headers",
        }

    if any(not formula.startswith("=") for formula in formulas):
        return {
            "status": "error",
            "reason": "invalid_formula",
        }

    write_attempted = False
    change = None

    try:
        # 1. Find and checkpoint the destination.
        original = inspect_range(
            workbook_id,
            sheet_name,
            key_column_index,
            len(formulas),
        ).result()

        if original["status"] != "success":
            return original

        # 2. Request one approval.
        decision = interrupt({
            "type": "column_range_fill_approval",
            "workbook_id": workbook_id,
            "sheet_name": sheet_name,
            "address": original["address"],
            "cell_count": original["cell_count"],
            "headers": headers,
            "formulas": formulas,
            "will_overwrite": False,
            "sources": sources,
        })

        if decision is not True:
            return {
                "status": "cancelled",
                "reason": "write_rejected",
                "message": DECLINED_MESSAGE,
            }

        # Approved: recheck the live source before touching anything.
        if revalidate is not None:
            problem = revalidate()

            if problem is not None:
                # The caller's own message, if any, takes precedence.
                return {"message": CHANGED_MESSAGE, **problem}

        # 3. Resolve the original destination.
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]

        target = sheet.range(original["address"])
        counta = app.api.WorksheetFunction.CountA

        # 4. Revalidate the approved rectangle.
        if (
            target.shape != tuple(original["shape"])
            or counta(target.api) > 0
            or target.api.MergeCells is not False
            or target.api.HasSpill is not False
            or sheet.api.FilterMode
            or sheet.api.ProtectContents
            or sheet.api.ListObjects.Count > 0
        ):
            return {
                "status": "cancelled",
                "reason": "destination_changed",
                "message": CHANGED_MESSAGE,
            }

        start_column = original["start_column"]
        end_column = original["end_column"]
        end_row = original["end_row"]

        data_range = sheet.range(
            (2, start_column),
            (end_row, end_column),
        )

        # 5. Write all headers in one assignment.
        header_range = sheet.range(
            (1, start_column),
            (1, end_column),
        )

        change = record_column_fill(workbook_id, sheet, target.address, sources)
        write_attempted = True

        # Apostrophe prefix preserves literal header text.
        header_range.api.Value2 = (
            tuple("'" + header for header in headers),
        )

        # 6. Fill each output column.
        data_range.number_format = "General"

        for offset, formula in enumerate(formulas):
            column_index = start_column + offset

            formula_range = sheet.range(
                (2, column_index),
                (end_row, column_index),
            )

            formula_range.formula2 = formula

        # 7. Calculate and verify.
        sheet.api.Calculate()

        actual_headers = header_range.options(ndim=2).value[0]

        if actual_headers != headers:
            return {
                "status": "error",
                "reason": "header_verification_failed",
                "workbook_may_be_modified": True,
            }

        expected_count = (end_row - 1) * len(formulas)

        if (
            data_range.api.HasFormula is not True
            or target.api.HasSpill is not False
        ):
            return {
                "status": "error",
                "reason": "write_verification_failed",
                "expected_formula_cells": expected_count,
                "workbook_may_be_modified": True,
            }

        written_count = expected_count

        # Inherit formatting from the adjacent existing header.
        formatting_warning = None

        try:
            if start_column > 1:
                source_header = sheet.cells(1, start_column - 1)

                source_header.api.Copy()

                try:
                    header_range.api.PasteSpecial(Paste=-4122)
                finally:
                    app.api.CutCopyMode = False

            # Fit column widths to the newly written content.
            target.columns.autofit()

        except Exception as exc:
            formatting_warning = str(exc)

        change.succeeded()

        return {
            "status": "success",
            "workbook_id": workbook_id,
            "sheet": sheet_name,
            "address": target.address,
            "headers": headers,
            "columns_added": len(headers),
            "formula_cells_written": written_count,
            "cells_written": written_count + len(headers),
            "formatting_warning": formatting_warning,
        }

    except GraphInterrupt:
        raise

    except Exception as exc:
        return {
            "status": "error",
            "reason": "excel_operation_failed",
            "error": str(exc),
            "workbook_may_be_modified": write_attempted,
        }

    finally:
        if change is not None:
            change.finish()

@tool
def write_cell(
    workbook_id: str,
    sheet_name: str,
    cell_address: str,
    value: str | int | float | bool,
) -> dict:
    """Write a value or formula into one Excel cell.

    An empty cell is written directly. Overwriting an occupied cell pauses
    for the user's approval, which this tool requests itself.

    Args:
        workbook_id: Workbook ID from the Excel environment.
        sheet_name: Target worksheet.
        cell_address: Single-cell Excel address, e.g. E14.
        value: Number, text, boolean, or Excel formula starting with =.
    """
    if value is None:
        return {"status": "error", "reason": "empty_input"}

    change = None

    try:
        # The tool body runs again when the user answers. Nothing live is
        # read before that answer, so a rejection needs no workbook.
        original = inspect_cell(
            workbook_id,
            sheet_name,
            cell_address,
        ).result()

        if not original["single_cell"]:
            return {
                "status": "error",
                "reason": "invalid_cell_address",
            }

        address = original["address"]
        existing_value = original["existing_value"]
        existing_formula = original["existing_formula"]

        logger.debug("Original value: %r", existing_value)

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
        ):
            return {
                "status": "unchanged",
                "reason": "identical_content",
                "workbook_id": workbook_id,
                "sheet": sheet_name,
                "address": address,
                "value": existing_value,
                "formula": existing_formula if has_formula else None,
                "data_type": get_data_type(existing_value),
            }

        if original["ignored_reason"]:
            return {
                "status": "error",
                "reason": "write_would_be_ignored",
                "message": original["ignored_reason"],
            }

        # Request approval if the original cell was occupied. An error
        # constant reads as an empty value, but its formula text shows it.
        if existing_value is not None or existing_formula not in (None, ""):
            logger.debug("About to interrupt")
            decision = interrupt({
                "type": "overwrite_approval",
                "workbook_id": workbook_id,
                "sheet_name": sheet_name,
                "address": address,
                "existing_value": existing_value,
                "existing_formula": existing_formula,
                "proposed_value": value,
                })

            logger.debug("Interrupt block passed")
            if decision is not True:
                return {
                    "status": "cancelled",
                    "reason": "overwrite_rejected",
                    "message": DECLINED_MESSAGE,
                    }

        # TODO (post-V1):
        # If the cell changed during approval but its current
        # content matches the requested content, consider
        # returning "unchanged" instead of "cancelled".
        # Preserve formula/value distinctions and user rejection.

        # Resolve the live cell only now that the write may go ahead.
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]
        cell = sheet.range(cell_address)

        # Verify that the cell has not changed since inspection.
        if (
            cell.value != existing_value
            or cell.formula != existing_formula
            ):
            return {
                "status": "cancelled",
                "reason": "cell_content_changed",
                "message": CHANGED_MESSAGE,
                }

        # Merged cells or an array may have appeared while approval was pending.
        ignored = ignored_write_reason(cell)

        if ignored:
            return {
                "status": "cancelled",
                "reason": "write_would_be_ignored",
                "message": f"{ignored} Nothing was changed.",
            }

        change = record_cell_write(workbook_id, sheet, address)

        # Write the requested content.
        with single_cell_writes(sheet) as contained:
            # Without protection, one write could fill or grow a table.
            if not contained and sheet.api.ListObjects.Count:
                return {
                    "status": "error",
                    "reason": "table_protection_unavailable",
                    "message": (
                        "Excel's table autofill could not be switched off, so "
                        "nothing was written."
                    ),
                }

            if isinstance(value, str) and value.startswith("="):
                cell.formula = value
            else:
                cell.value = value

        change.succeeded()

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

    finally:
        if change is not None:
            change.finish()
