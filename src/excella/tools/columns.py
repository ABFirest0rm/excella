import re
import json
from typing import Annotated


import xlwings as xw
from langchain_core.tools import tool, InjectedToolCallId
from langgraph.types import Command
from langchain_core.messages import ToolMessage

from excella.excel.environment import get_excel_environment


@tool
def search_columns(
    pattern: str,
    tool_call_id: Annotated[str, InjectedToolCallId],
    workbook_id: str | None = None,
    sheet_name: str | None = None,
) -> dict | Command:
    """Search column headers across open Excel workbooks.

    If no workbook or sheet is specified, search in priority order:
    1. Active sheet of active workbook.
    2. Other sheets of active workbook.
    3. Sheets of other open workbooks.

    Stop at the first search level containing matches.

    If workbook_id or sheet_name is supplied, restrict the
    search to that scope. A sheet name without a workbook
    is searched across workbooks, prioritizing the active one.

    Args:
        pattern: Regex for matching column headers.
        workbook_id: Optional workbook ID from Excel environment.
        sheet_name: Optional worksheet name.
    """

    # Validate regex
    if len(pattern) > 200:
        return {"error": "Regex pattern is too long."}

    try:
        regex = re.compile(pattern, re.IGNORECASE)
    except re.error as exc:
        return {"error": f"Invalid regex pattern: {exc}"}

    environment = get_excel_environment()

    active_id = environment.active_workbook_id

    if not environment.workbooks:
        return {"error": "No open Excel workbooks found."}

    # Locate the requested workbook, if specified
    if workbook_id is not None:
        if not any(
            wb.id == workbook_id
            for wb in environment.workbooks
        ):
            return {"error": f"Workbook not found: {workbook_id}"}

    # Search a single sheet and return all matching headers
    def search_sheet(wb, sheet):
        pid, workbook_name = wb.id.split(":", 1)

        try:
            app = xw.apps[int(pid)]
            book = app.books[workbook_name]
            ws = book.sheets[sheet]

            last_col = ws.used_range.last_cell.column

            headers = ws.range(
                (1, 1), (1, last_col)
            ).value

            if not isinstance(headers, list):
                headers = [headers]

        except (ValueError, KeyError, IndexError,
                AttributeError, OSError) as exc:
            return [], str(exc)

        matches = []

        for index, header in enumerate(headers, start=1):
            if header is None:
                continue

            if regex.search(str(header)):
                matches.append({
                    "workbook_id": wb.id,
                    "workbook": wb.name,
                    "sheet": sheet,
                    "column_index": index,
                    "header": str(header),
                })

        return matches, None

    # Build prioritized search groups
    groups = []

    active_wb = next(
        (wb for wb in environment.workbooks
         if wb.id == active_id),
        None,
    )

    if workbook_id is not None:
        workbooks = [
            wb for wb in environment.workbooks
            if wb.id == workbook_id
        ]
    else:
        workbooks = (
            ([active_wb] if active_wb else [])
            + [
                wb for wb in environment.workbooks
                if wb.id != active_id
            ]
        )

    # Validate explicitly requested sheet
    if sheet_name is not None:
        if not any(
            s.name == sheet_name
            for wb in workbooks
            for s in wb.sheets
        ):
            return {
                "error": "sheet_not_found",
                "requested_sheet": sheet_name,
                "searched_workbooks": [wb.name for wb in workbooks],
                "available_sheets": {
                    wb.name: [s.name for s in wb.sheets]
                    for wb in workbooks
                },
            }

    if sheet_name is not None:
        # Search only the named sheet
        # Active workbook gets priority
        for wb in workbooks:
            if any(s.name == sheet_name for s in wb.sheets):
                groups.append([(wb, sheet_name)])

    elif workbook_id is not None:
        # Specific workbook: active sheet first
        wb = workbooks[0]

        groups.append([(wb, wb.active_sheet)])
        groups.append([
            (wb, s.name)
            for s in wb.sheets
            if s.name != wb.active_sheet
        ])

    else:
        # 1. Active sheet
        if active_wb:
            groups.append([
                (active_wb, active_wb.active_sheet)
            ])

            # 2. Other sheets in active workbook
            groups.append([
                (active_wb, s.name)
                for s in active_wb.sheets
                if s.name != active_wb.active_sheet
            ])

        # 3. Other open workbooks
        groups.append([
            (wb, s.name)
            for wb in workbooks
            if wb.id != active_id
            for s in wb.sheets
        ])

    if not groups or not any(groups):
        return {
            "error": "No worksheets found in the requested scope."
        }

    # Search level by level
    all_matches = []
    errors = []
    searched = []

    for group in groups:
        group_matches = []

        for wb, sheet in group:
            matches, error = search_sheet(wb, sheet)

            searched.append({
                "workbook": wb.name,
                "sheet": sheet,
            })

            if error:
                errors.append({
                    "workbook": wb.name,
                    "sheet": sheet,
                    "error": error,
                })
                continue

            group_matches.extend(matches)

        if group_matches:
            all_matches = group_matches
            break

    count = len(all_matches)

    if count == 0:
        status = "no_match"
    elif count == 1:
        status = "single_match"
    else:
        status = "multiple_matches"

    result = {
        "status": status,
        "pattern": pattern,
        "active_workbook_id": active_id,
        "matches": all_matches,
        "total_matches": count,
        "searched": searched,
        "errors": errors,
    }

    if status == "single_match":

        match = all_matches[0]

        return Command(
            update={
                "working_context": {
                    "workbook_id": match["workbook_id"],
                    "sheet_name": match["sheet"],
                    "column_index": match["column_index"],
                    "column_name": match["header"],
                },
                "messages": [
                    ToolMessage(
                        content=json.dumps(result),
                        tool_call_id=tool_call_id,
                    )
                ],
            }
        )

    return result