
import re

import xlwings as xw
from langchain_core.tools import tool


@tool
def search_columns(
    workbook_id: str,
    sheet_name: str,
    pattern: str,
) -> dict:
    """Search Excel column headers using a regular expression.

    Use this tool when you need to identify columns by name
    or meaning before performing an Excel operation.

    Args:
        workbook_id: Workbook ID from the Excel environment.
        sheet_name: Name of the worksheet to search.
        pattern: Regex pattern for matching column headers.
    """

    # Basic validation
    if len(pattern) > 200:
        return {"error": "Regex pattern is too long."}

    try:
        regex = re.compile(pattern, re.IGNORECASE)
    except re.error as exc:
        return {"error": f"Invalid regex pattern: {exc}"}

    # Locate workbook
    try:
        pid, workbook_name = workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[sheet_name]

    except (ValueError, KeyError, IndexError, AttributeError, OSError) as exc:
        return {"error": f"Could not locate workbook or sheet: {exc}"}

    # V1 assumes headers are in row 1
    last_col = sheet.used_range.last_cell.column

    headers = sheet.range((1, 1), (1, last_col)).value

    if not isinstance(headers, list):
        headers = [headers]

    matches = []

    for index, header in enumerate(headers, start=1):
        if header is None:
            continue

        if regex.search(str(header)):
            matches.append({
                "column_index": index,
                "header": str(header),
            })

    return {
        "workbook": workbook_name,
        "sheet": sheet_name,
        "pattern": pattern,
        "matches": matches,
        "total_matches": len(matches),
    }
