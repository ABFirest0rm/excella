import xlwings as xw
from langchain_core.tools import tool

from langgraph.errors import GraphInterrupt
from langgraph.func import task

from excella.tools.cells import fill_column_range
from excella.tools.aggregations import column_letter, validate_column_header
from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)
from excella.excel.formulas import build_xlookup_formula
from excella.excel.evaluation import evaluate_formula
from excella.excel.lookup_results import (
    GroupResult,
    group_contiguous_columns,
    merge_lookup_results,
)
from excella.schemas import (
    ExecuteLookupArgs,
    LookupPlan,
    LookupCellReference,
    AddLookupColumnsArgs,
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
        return_column_indices: Return column indices in the order the
                               user wants them. Columns do not need to
                               be adjacent. Include each column once.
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

    # Noncontiguous and reordered columns are handled by execute_lookup,
    # which evaluates one formula per contiguous run.
    if len(set(return_column_indices)) != len(return_column_indices):
        return {
            "status": "error",
            "reason": "duplicate_return_columns",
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

    A successful result includes "fields": one entry per requested
    column, in the plan's order, with header, column, value and
    data_type. data_type "blank" means the matched cell is empty.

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

        qualifier_sheet: str | None = None
        qualifier_book: str | None = None

        if source_book_name != execution_book.name:
            qualifier_book = source_book_name
            qualifier_sheet = source_sheet_name

        elif source_sheet_name != execution_sheet.name:
            qualifier_sheet = source_sheet_name

        start_row = validated_plan.start_row
        end_row = validated_plan.end_row

        lookup_column = validated_plan.lookup_column_index
        return_columns = validated_plan.return_column_indices

        def source_range(first_column: int, last_column: int) -> str:
            # Keep source ranges absolute.
            return format_range_reference(
                start_row,
                first_column,
                end_row,
                last_column,
                start_absolute_row=True,
                start_absolute_column=True,
                end_absolute_row=True,
                end_absolute_column=True,
                sheet_name=qualifier_sheet,
                workbook_name=qualifier_book,
            )

        lookup_array = source_range(lookup_column, lookup_column)

        # Resolve the lookup key.
        lookup_argument: str | int | float | bool | None = lookup_value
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
            cell_qualifier_sheet: str | None = None
            cell_qualifier_book: str | None = None

            if cell_book.name != execution_book.name:
                cell_qualifier_book = cell_book.name
                cell_qualifier_sheet = cell_sheet.name

            elif cell_sheet.name != execution_sheet.name:
                cell_qualifier_sheet = cell_sheet.name

            # Keep the lookup cell reference relative.
            lookup_argument = format_cell_reference(
                lookup_cell.row_index,
                lookup_cell.column_index,
                sheet_name=cell_qualifier_sheet,
                workbook_name=cell_qualifier_book,
            )

            lookup_is_reference = True

        if lookup_argument is None:
            return {
                "status": "error",
                "reason": "provide_exactly_one_lookup_key",
            }

        # One XLOOKUP per contiguous run of return columns, so
        # noncontiguous and reordered requests need no model reasoning.
        group_results = []

        for group in group_contiguous_columns(return_columns):
            return_array = source_range(group[0], group[-1])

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
                allow_arrays=len(group) > 1,
            )

            group_results.append(GroupResult(
                columns=group,
                formula=formula,
                return_array=return_array,
                result=result,
            ))

        merged = merge_lookup_results(
            validated_plan.expected_return_headers,
            return_columns,
            group_results,
        )

        return {
            **merged,
            "lookup_array": lookup_array,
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

# A header renamed after approval changes what a column means, so only the
# user may say whether to go on. The graph enforces this flag.
CONFIRM_MESSAGE = (
    "A column header changed while approval was pending, so nothing was "
    "changed. The user did not decline. Do not search, replan or retry until "
    "the user confirms which column they mean."
)


def describe_header_change(result: dict) -> str:
    """One sentence naming the old and current header of a mismatch result."""

    actual = result.get("actual_header")
    now = (
        "is now empty"
        if actual in (None, "")
        else f'now reads "{actual}"'
    )

    return (
        f"The header in {result['sheet_name']} column "
        f"{column_letter(result['column_index'])} was "
        f'"{result["expected_header"]}" and {now}.'
    )


def prepare_enrichment(request: dict) -> dict:
    """Validate the live source and destination key and build the formulas.

    Read-only. Returns {"status": "ready", "headers", "formulas", "sources"}
    or an error result.
    """

    plan = LookupPlan.model_validate(request["plan"])
    destination_workbook_id = request["destination_workbook_id"]
    destination_sheet_name = request["destination_sheet_name"]
    key_column_index = request["key_column_index"]
    expected_key_header = request["expected_key_header"]
    headers = request["headers"]
    if_not_found = request["if_not_found"]
    match_mode = request["match_mode"]
    search_mode = request["search_mode"]

    # 1. Revalidate the existing source plan.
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

    validated_plan = LookupPlan.model_validate(current_plan)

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

    # 2. Resolve the destination workbook and sheet.
    pid, workbook_name = destination_workbook_id.split(":", 1)

    app = xw.apps[int(pid)]
    workbook = app.books[workbook_name]
    sheet = workbook.sheets[destination_sheet_name]

    # V1 enrichment supports same-workbook lookups.
    if validated_plan.workbook_id != destination_workbook_id:
        return {
            "status": "error",
            "reason": "cross_workbook_write_not_supported",
        }

    # 3. Validate the destination lookup key header.
    actual_header = sheet.cells(1, key_column_index).value

    if not validate_column_header(
        actual_header,
        expected_key_header,
    ):
        return {
            "status": "error",
            "reason": "destination_header_mismatch",
            "sheet_name": sheet.name,
            "column_index": key_column_index,
            "expected_header": expected_key_header,
            "actual_header": actual_header,
        }

    # 4. Determine output headers.
    output_headers = (
        validated_plan.expected_return_headers
        if headers is None
        else headers
    )

    return_columns = validated_plan.return_column_indices

    if len(output_headers) != len(return_columns):
        return {
            "status": "error",
            "reason": "header_count_mismatch",
        }

    # 5. Determine source sheet qualification.
    qualifier_sheet = (
        validated_plan.sheet_name
        if validated_plan.sheet_name != sheet.name
        else None
    )

    # Build a fully absolute single-column source range.
    def source_range(column_index: int) -> str:
        return format_range_reference(
            validated_plan.start_row,
            column_index,
            validated_plan.end_row,
            column_index,
            start_absolute_row=True,
            start_absolute_column=True,
            end_absolute_row=True,
            end_absolute_column=True,
            sheet_name=qualifier_sheet,
        )

    lookup_array = source_range(
        validated_plan.lookup_column_index
    )

    # 6. Build the relative destination key reference.
    # For column A, this produces $A2.
    lookup_argument = format_cell_reference(
        2,
        key_column_index,
        absolute_column=True,
    )

    # 7. Generate one scalar XLOOKUP per return column.
    formulas = []

    for column_index in return_columns:
        formula = build_xlookup_formula(
            lookup_argument,
            lookup_array,
            source_range(column_index),
            lookup_value_is_reference=True,
            if_not_found=if_not_found,
            match_mode=match_mode,
            search_mode=search_mode,
        )

        formulas.append(formula)

    def column(sheet_name: str, index: int, header: str) -> dict:
        return {
            "sheet_name": sheet_name,
            "column": column_letter(index),
            "header": header,
        }

    return {
        "status": "ready",
        "headers": output_headers,
        "formulas": formulas,
        # Shown in the approval, so a renamed column is recognisable.
        "sources": {
            "key": column(sheet.name, key_column_index, expected_key_header),
            "match": column(
                validated_plan.sheet_name,
                validated_plan.lookup_column_index,
                validated_plan.expected_lookup_header,
            ),
            "returns": [
                column(validated_plan.sheet_name, index, header)
                for index, header in zip(
                    return_columns, validated_plan.expected_return_headers
                )
            ],
        },
    }


@task
def prepare_enrichment_task(request: dict) -> dict:
    """``prepare_enrichment``, checkpointed like chart planning.

    A tool body runs again from the top when the user answers. The saved
    result means nothing live is read before the answer is known, so a
    rejection can never be reported as stale data.
    """

    return prepare_enrichment(request)


@tool(args_schema=AddLookupColumnsArgs)
def add_lookup_columns(
    plan: LookupPlan,
    destination_workbook_id: str,
    destination_sheet_name: str,
    key_column_index: int,
    expected_key_header: str,
    headers: list[str] | None = None,
    if_not_found: str | int | float | bool | None = None,
    match_mode: int = 0,
    search_mode: int = 1,
) -> dict:
    """Append columns populated with XLOOKUP formulas.

    Uses a validated source lookup plan and a discovered
    destination key column.

    New columns are appended without overwriting existing data.
    Requires user approval before writing.

    Optional headers override the source return column names.
    """

    try:
        request = {
            "plan": plan.model_dump(),
            "destination_workbook_id": destination_workbook_id,
            "destination_sheet_name": destination_sheet_name,
            "key_column_index": key_column_index,
            "expected_key_header": expected_key_header,
            "headers": headers,
            "if_not_found": if_not_found,
            "match_mode": match_mode,
            "search_mode": search_mode,
        }

        # 1. Plan once; the result is reused when the tool resumes.
        planned = prepare_enrichment_task(request).result()

        if planned["status"] != "ready":
            return planned

        # 2. After approval, the same checks run again on live data.
        def revalidate() -> dict | None:
            current = prepare_enrichment(request)

            if (
                current["status"] == "header_mismatch"
                or current.get("reason") == "destination_header_mismatch"
            ):
                return {
                    **current,
                    "needs_user_confirmation": True,
                    "message": CONFIRM_MESSAGE,
                }

            if current["status"] != "ready":
                return current

            if current != planned:
                return {"status": "error", "reason": "stale_plan"}

            return None

        # 3. Delegate placement, approval and writing.
        return fill_column_range(
            workbook_id=destination_workbook_id,
            sheet_name=destination_sheet_name,
            key_column_index=key_column_index,
            headers=planned["headers"],
            formulas=planned["formulas"],
            revalidate=revalidate,
            sources=planned["sources"],
        )

    except GraphInterrupt:
        raise

    except Exception as exc:
        return {
            "status": "error",
            "reason": "lookup_enrichment_failed",
            "message": str(exc),
        }


add_lookup_columns.handle_validation_error = (
    lambda exc: f"Invalid enrichment arguments: {exc}"
)