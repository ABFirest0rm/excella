import xlwings as xw
from langchain_core.tools import tool

from excella.tools.aggregations import validate_column_header
from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)
from excella.excel.formulas import build_xlookup_formula
from excella.excel.evaluation import evaluate_formula
from excella.schemas import (
    ExecuteLookupArgs,
    LookupPlan,
    LookupCellReference,
)


@tool
def plan_lookup(
    workbook_id: str,
    sheet_name: str,
    lookup_column_index: int,
    expected_lookup_header: str,
    return_column_indices: list[int],
    expected_return_headers: list[str],
) -> dict:
    """Prepare source ranges for a vertical XLOOKUP.

    Validates discovered columns and determines aligned
    lookup and return ranges without modifying Excel.

    Assumes headers are in row 1 and data starts in row 2.

    Args:
        workbook_id: Workbook identifier from column discovery.
        sheet_name: Worksheet containing the lookup table.
        lookup_column_index: One-based lookup column index.
        expected_lookup_header: Discovered lookup column header.
        return_column_indices: Contiguous return column indices
                               in ascending order.
        expected_return_headers: Discovered return headers,
                                 in the same order as the indices.
    """

    if not return_column_indices:
        return {"status": "error", "reason": "no_return_columns"}

    if len(return_column_indices) != len(expected_return_headers):
        return {"status": "error", "reason": "header_count_mismatch"}

    all_indices = [
        lookup_column_index,
        *return_column_indices,
    ]

    if any(not 1 <= index <= 16384 for index in all_indices):
        return {"status": "error", "reason": "invalid_column_index"}

    if any(
        right != left + 1
        for left, right in zip(
            return_column_indices,
            return_column_indices[1:],
        )
    ):
        return {
            "status": "error",
            "reason": "noncontiguous_return_columns",
        }

    try:
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]

        expected_columns = [
            (lookup_column_index, expected_lookup_header),
            *zip(return_column_indices, expected_return_headers),
        ]

        for column_index, expected_header in expected_columns:
            actual_header = sheet.cells(1, column_index).value

            if not validate_column_header(
                actual_header,
                expected_header,
            ):
                return {
                    "status": "header_mismatch",
                    "workbook_id": workbook_id,
                    "sheet_name": sheet_name,
                    "column_index": column_index,
                    "expected_header": expected_header,
                    "actual_header": (
                        str(actual_header)
                        if actual_header is not None
                        else None
                    ),
                }

        last_row = sheet.cells.last_cell.row

        # Determine the lookup column's data boundary.
        bottom_cell = sheet.cells(last_row, lookup_column_index)

        lookup_last_row = (
            last_row
            if bottom_cell.formula not in (None, "")
            else bottom_cell.end("up").row
        )

        if lookup_last_row < 2:
            return {
                "status": "error",
                "reason": "no_lookup_data",
            }

        # Inspect return column boundaries.
        return_last_rows = []

        for column_index in return_column_indices:
            bottom_cell = sheet.cells(last_row, column_index)

            return_last_row = (
                last_row
                if bottom_cell.formula not in (None, "")
                else bottom_cell.end("up").row
            )

            return_last_rows.append(return_last_row)

        plan = {
            "workbook_id": workbook_id,
            "workbook_name": workbook.name,
            "sheet_name": sheet.name,
            "lookup_column_index": lookup_column_index,
            "expected_lookup_header": expected_lookup_header,
            "return_column_indices": return_column_indices,
            "expected_return_headers": expected_return_headers,
            "start_row": 2,
            "end_row": lookup_last_row,
            "return_last_rows": return_last_rows,
        }

        if any(
            row > lookup_last_row
            for row in return_last_rows
        ):
            return {
                **plan,
                "status": "needs_review",
                "reason": "return_data_beyond_lookup_range",
            }

        last_formula = sheet.cells(
            lookup_last_row,
            lookup_column_index,
        ).formula

        if (
            isinstance(last_formula, str)
            and last_formula.startswith("=")
        ):
            return {
                **plan,
                "status": "needs_review",
                "reason": "last_lookup_cell_is_formula",
            }

        return {
            **plan,
            "status": "ready",
        }

    except Exception as exc:
        return {
            "status": "error",
            "reason": "excel_inspection_failed",
            "message": str(exc),
        }


@tool(args_schema=ExecuteLookupArgs)
def execute_lookup(
    plan: LookupPlan,
    execution_workbook_id: str,
    execution_sheet_name: str,
    lookup_value: str | int | float | bool | None = None,
    lookup_cell: LookupCellReference | None = None,
    if_not_found: str | int | float | bool | None = None,
    match_mode: int = 0,
    search_mode: int = 1,
) -> dict:
    """Execute a validated XLOOKUP without modifying Excel.

    Provide exactly one of lookup_value or lookup_cell.

    Args:
        plan: Ready source plan returned by plan_lookup.
              Pass the complete plan without modifying its fields.
        execution_workbook_id: Workbook where evaluation occurs.
        execution_sheet_name: Worksheet where evaluation occurs.
        lookup_value: Literal value to search for.
        lookup_cell: Reference to the cell containing the lookup key.
                     Coordinates are one-based.
        if_not_found: Exact literal replacement value requested
                      by the user when no match exists.
                      Preserve its value and type.
                      Use None when no fallback is requested.
        match_mode: 0 exact, -1 next smaller, 1 next larger,
                    2 wildcard. Default is exact.
        search_mode: 1 first-to-last, -1 last-to-first.
                     Binary search is not supported.
    """

    # Exactly one lookup key must be provided.
    if (lookup_value is None) == (lookup_cell is None):
        return {
            "status": "error",
            "reason": "provide_exactly_one_lookup_key",
        }

    try:
        # Revalidate the source against live Excel.
        current_plan = plan_lookup.invoke({
            "workbook_id": plan.workbook_id,
            "sheet_name": plan.sheet_name,
            "lookup_column_index": plan.lookup_column_index,
            "expected_lookup_header": plan.expected_lookup_header,
            "return_column_indices": plan.return_column_indices,
            "expected_return_headers": plan.expected_return_headers,
        })

        if current_plan["status"] != "ready":
            return current_plan

        # Convert the fresh, ready plan into a validated model.
        validated_plan = LookupPlan.model_validate(current_plan)

        # Reject plans whose boundaries have changed.
        if (
            plan.start_row != validated_plan.start_row
            or plan.end_row != validated_plan.end_row
            or plan.return_last_rows != validated_plan.return_last_rows
        ):
            return {
                "status": "error",
                "reason": "stale_plan",
                "current_plan": current_plan,
            }

        # Resolve source and execution workbook identities.
        source_pid, _ = validated_plan.workbook_id.split(":", 1)

        execution_pid, execution_book_name = (
            execution_workbook_id.split(":", 1)
        )

        if int(source_pid) != int(execution_pid):
            return {
                "status": "error",
                "reason": "cross_instance_lookup_not_supported",
            }

        app = xw.apps[int(execution_pid)]
        execution_book = app.books[execution_book_name]
        execution_sheet = execution_book.sheets[
            execution_sheet_name
        ]

        # Determine source reference qualification.
        source_book_name = validated_plan.workbook_name
        source_sheet_name = validated_plan.sheet_name

        qualifiers = {}

        if source_book_name != execution_book.name:
            qualifiers = {
                "workbook_name": source_book_name,
                "sheet_name": source_sheet_name,
            }

        elif source_sheet_name != execution_sheet.name:
            qualifiers = {
                "sheet_name": source_sheet_name,
            }

        # Keep both source ranges absolute.
        reference_options = {
            "start_absolute_row": True,
            "start_absolute_column": True,
            "end_absolute_row": True,
            "end_absolute_column": True,
            **qualifiers,
        }

        start_row = validated_plan.start_row
        end_row = validated_plan.end_row

        lookup_column = validated_plan.lookup_column_index
        return_columns = validated_plan.return_column_indices

        lookup_array = format_range_reference(
            start_row,
            lookup_column,
            end_row,
            lookup_column,
            **reference_options,
        )

        return_array = format_range_reference(
            start_row,
            return_columns[0],
            end_row,
            return_columns[-1],
            **reference_options,
        )

        # Resolve the lookup key.
        lookup_argument = lookup_value
        lookup_is_reference = False

        if lookup_cell is not None:

            cell_pid, cell_book_name = (
                lookup_cell.workbook_id.split(":", 1)
            )

            if int(cell_pid) != int(execution_pid):
                return {
                    "status": "error",
                    "reason": "cross_instance_lookup_not_supported",
                }

            cell_book = app.books[cell_book_name]
            cell_sheet = cell_book.sheets[
                lookup_cell.sheet_name
            ]

            # Determine lookup cell reference qualification.
            cell_qualifiers = {}

            if cell_book.name != execution_book.name:
                cell_qualifiers = {
                    "workbook_name": cell_book.name,
                    "sheet_name": cell_sheet.name,
                }

            elif cell_sheet.name != execution_sheet.name:
                cell_qualifiers = {
                    "sheet_name": cell_sheet.name,
                }

            # Keep the lookup cell reference relative.
            lookup_argument = format_cell_reference(
                lookup_cell.row_index,
                lookup_cell.column_index,
                **cell_qualifiers,
            )

            lookup_is_reference = True

        # Construct the XLOOKUP formula.
        formula = build_xlookup_formula(
            lookup_argument,
            lookup_array,
            return_array,
            lookup_value_is_reference=lookup_is_reference,
            if_not_found=if_not_found,
            match_mode=match_mode,
            search_mode=search_mode,
        )

        # Execute through the generic evaluator.
        result = evaluate_formula(
            execution_sheet,
            formula,
            allow_arrays=len(return_columns) > 1,
        )

        return {
            **result,
            "formula": formula,
            "lookup_array": lookup_array,
            "return_array": return_array,
            "source_workbook_id": validated_plan.workbook_id,
            "source_sheet_name": source_sheet_name,
            "execution_workbook_id": execution_workbook_id,
            "execution_sheet_name": execution_sheet.name,
        }

    except Exception as exc:
        return {
            "status": "error",
            "reason": "lookup_execution_failed",
            "message": str(exc),
        }


execute_lookup.handle_validation_error = (
    lambda exc: f"Invalid lookup arguments: {exc}"
)
