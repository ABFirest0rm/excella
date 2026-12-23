
import xlwings as xw

from ..schemas import ExcelEnvironment, WorkbookInfo, SheetInfo


def get_excel_environment() -> ExcelEnvironment:
    """Collect metadata from all accessible running Excel instances."""

    workbooks = []
    active_workbook_id = None

    # Identify the active Excel instance, if available.
    active_app = xw.apps.active
    active_pid = active_app.pid if active_app else None

    # Inspect every running Excel instance.
    for app in xw.apps:
        active_book = app.books.active
        active_book_name = active_book.name if active_book else None

        for book in app.books:
            # Distinguish workbooks across Excel processes.
            workbook_id = f"{app.pid}:{book.name}"

            # Unsaved workbooks have no directory path.
            directory = book.api.Path
            path = book.fullname if directory else None

            sheets = [
                SheetInfo(name=sheet.name)
                for sheet in book.sheets
            ]

            workbook = WorkbookInfo(
                id=workbook_id,
                name=book.name,
                path=path,
                sheets=sheets,
                active_sheet=book.sheets.active.name,
            )

            workbooks.append(workbook)

            # Record the selected workbook in the active Excel instance.
            if (
                app.pid == active_pid
                and book.name == active_book_name
            ):
                active_workbook_id = workbook_id

    return ExcelEnvironment(
        workbooks=workbooks,
        active_workbook_id=active_workbook_id,
    )


def has_visible_excel_window() -> bool:
    """True if an Excel window is on screen, even with no workbook open.

    xlwings only lists instances that have a workbook window, and reports
    nothing (no error) both when Excel is closed and when it is open and
    empty. Excel's top-level window (class XLMAIN) tells them apart. Hidden
    background instances are ignored.
    """

    import win32gui

    found: list[int] = []

    def collect(window: int, _: object) -> None:
        if (
            win32gui.GetClassName(window) == "XLMAIN"
            and win32gui.IsWindowVisible(window)
        ):
            found.append(window)

    win32gui.EnumWindows(collect, None)

    return bool(found)
