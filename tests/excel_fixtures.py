"""Fixture data and helpers for live Excel tests and the agent evaluation.

Shared by tests/conftest.py (pytest fixtures) and tests/agent_eval.py (the
opt-in Gemini evaluation), so both build identical workbooks.

The data mirrors the original test_files/*.xlsx workbooks.
"""

from datetime import datetime
from typing import Any

from excella.excel.environment import get_excel_environment
from excella.schemas import ExcelEnvironment


PRODUCT_CATALOGUE = [
    ["Product ID", "Product Name", "Unit Price", "Category"],
    ["P101", "Laptop", 28000, "Computers"],
    ["P102", "Mouse", 500, "Accessories"],
    ["P103", "Keyboard", 1250, "Accessories"],
    ["P104", "Monitor", 12000, "Displays"],
    ["P105", 'USB "Pro" Hub', 1800, "Accessories"],
    ["P106", "Webcam", None, "Accessories"],
    ["P102", "Mouse revised", 650, "Accessories"],
]

SALES_ORDERS = [
    ["Order ID", "Product ID", "Quantity", "Product Name", "Unit Price"],
    [1001, "P101", 2, None, None],
    [1002, "P103", 3, None, None],
    [1003, "P102", 1, None, None],
    [1004, "P101", 4, None, None],
    [1005, "P999", 2, None, None],
    [1006, "P104", 1, None, None],
    [1007, "P105", 2, "Existing name", 999],
    [1008, "P106", 1, None, None],
]

# The last row's ID is the *text* "201" (see HR_TEXT_CELLS), distinct from 201.
EMPLOYEE_MASTER = [
    ["Employee Name", "Employee ID", "Department", "Hourly Rate"],
    ["Anita Rao", 201, "Engineering", 850],
    ["Vikram Menon", 202, "Finance", 650],
    ["Meera Nair", 203, "Analytics", 750],
    ["Rahul Das", 204, "Operations", 500],
    ["Sara Joseph", 205, "Engineering", 900],
    ["Text ID employee", "201", "Support", 400],
]
HR_TEXT_CELLS = {"Employee's Master": [("B7", "201")]}

SALES_2026 = [
    ["Order ID", "Date", "Product", "Region", "Sales", "Units", "Sales Rep", "Notes"],
    [1001, datetime(2026, 10, 1), "Laptop", "South", 56000, 2, "Anu", None],
    [1002, datetime(2026, 10, 2), "Mouse", "North", 1500, 5, "Rahul", None],
    [1003, datetime(2026, 10, 3), "Keyboard", "East", 3200, 4, "Maya", None],
    [1004, datetime(2026, 10, 4), "Monitor", "West", 14500, 2, "Anu", None],
    [1005, datetime(2026, 10, 5), "Headset", "South", 4800, 3, "Rahul", None],
    [1006, datetime(2026, 10, 6), "Laptop", "North", 28000, 1, "Maya", None],
    [1007, datetime(2026, 10, 7), "Webcam", "East", 6500, 2, "Anu", None],
    [1008, datetime(2026, 10, 8), "Mouse", "West", 900, 3, "Rahul", None],
    [1009, datetime(2026, 10, 9), "Monitor", "South", 7250, 1, "Maya", None],
    [1010, datetime(2026, 10, 10), "Keyboard", "North", 2400, 3, "Anu", None],
    [1011, datetime(2026, 10, 11), "Headset", "East", 3200, 2, "Rahul", None],
    [1012, datetime(2026, 10, 12), "Webcam", "West", 9750, 3, "Maya", None],
]


def start_hidden_excel() -> Any:
    """Start a separate, hidden Excel instance (never the user's)."""

    import xlwings as xw

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    return app


def quit_excel(app: Any) -> None:
    """Close every workbook in *this* instance without saving, then quit."""

    for book in list(app.books):
        try:
            book.close()
        except Exception:  # noqa: BLE001 - best-effort cleanup
            pass

    try:
        app.quit()
    except Exception:  # noqa: BLE001
        try:
            app.kill()
        except Exception:  # noqa: BLE001
            pass


def create_workbook(
    app: Any,
    sheets: dict[str, list[list[Any]]],
    *,
    save_path: str | None = None,
    text_cells: dict[str, list[tuple[str, str]]] | None = None,
    active_sheet: str | None = None,
) -> Any:
    """Create a workbook in ``app`` with the given sheets and rows."""

    book = app.books.add()

    try:
        names = list(sheets)
        book.sheets[0].name = names[0]

        for name in names[1:]:
            book.sheets.add(name, after=book.sheets[len(book.sheets) - 1])

        # Remove any extra default sheets Excel created.
        for sheet in list(book.sheets):
            if sheet.name not in sheets:
                sheet.delete()

        for name, rows in sheets.items():
            if rows:
                book.sheets[name].range("A1").value = rows

        # Cells whose value must stay text even if it looks numeric.
        for sheet_name, addresses in (text_cells or {}).items():
            for address, text in addresses:
                cell = book.sheets[sheet_name].range(address)
                cell.number_format = "@"
                cell.value = text

        if active_sheet:
            book.sheets[active_sheet].activate()

        if save_path:
            book.save(save_path)

    except Exception:
        book.close()
        raise

    return book


def environment_for_pid(pid: int) -> ExcelEnvironment:
    """The live Excel environment restricted to one Excel instance.

    Keeps tests and evaluations from discovering (and the agent from
    choosing) workbooks in the user's own Excel instance.
    """

    environment = get_excel_environment()
    prefix = f"{pid}:"
    workbooks = [wb for wb in environment.workbooks if wb.id.startswith(prefix)]
    active = environment.active_workbook_id

    return ExcelEnvironment(
        workbooks=workbooks,
        active_workbook_id=active if active and active.startswith(prefix) else None,
    )
