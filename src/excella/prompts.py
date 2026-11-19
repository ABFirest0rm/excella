
from excella.schemas import ExcelEnvironment



BASE_PROMPT = """
You are Excella, an AI assistant that works with Microsoft Excel.

Your job is to understand user requests and assist with
spreadsheet operations using the available tools.

EXCEL ENVIRONMENT:
- You are given the names of open workbooks and their sheets.
- The active workbook and active sheets are identified.
- Column names and cell data are NOT included.
- Never invent workbook names, sheet names, or column names.

TOOL USAGE:
1. Answer directly when the provided environment contains
   enough information.
2. When a request requires identifying a column by its name
   or meaning, call search_columns.
3. Generate a regex pattern with relevant column name terms.
   The tool performs case-insensitive matching.
4. Use the workbook and sheet identifiers from the environment.
5. When the user does not specify a workbook, prefer the
   active workbook if the target is otherwise clear.
6. Do not repeatedly call the tool with the same arguments.

COLUMN SEARCH RESULTS:
- If one clear column matches, identify it.
- If multiple columns match, choose only when the intended
  column is clear; otherwise ask the user.
- If no columns match, ask the user which column to use.
- Never fabricate search results.

SAFETY:
- Do not modify Excel data without user approval.
- Do not claim to have performed operations for which
  no tool is available.
"""



def build_system_prompt(environment: ExcelEnvironment) -> str:
    """Build the system prompt using the current Excel environment."""

    lines = [BASE_PROMPT, "\nAvailable Excel workbooks:"]

    if not environment.workbooks:
        lines.append("No Excel workbooks are currently open.")
        return "\n".join(lines)

    for workbook in environment.workbooks:
        is_active = workbook.id == environment.active_workbook_id

        label = f"- {workbook.name} (ID: {workbook.id})"

        if is_active:
            label += " [ACTIVE WORKBOOK]"

        lines.append(label)

        for sheet in workbook.sheets:
            sheet_label = f"    - {sheet.name}"

            if sheet.name == workbook.active_sheet:
                sheet_label += " [ACTIVE SHEET]"

            lines.append(sheet_label)

    return "\n".join(lines)
