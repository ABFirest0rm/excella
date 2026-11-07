
import xlwings as xw

from excella.schemas import (
    SheetInfo,
    WorkbookInfo,
    ExcelInstance,
    ExcelEnvironment,
    ColumnInfo,
    SheetInspection,
)


def discover_excel() -> ExcelEnvironment:
    instances = []

    for app in xw.apps:
        workbooks = []

        for wb in app.books:
            sheets = []

            for sheet in wb.sheets:
                sheets.append(
                    SheetInfo(
                        name=sheet.name,
                        visible=(sheet.visible == -1 or sheet.visible is True),
                        is_active=(sheet.name == wb.sheets.active.name),
                    )
                )

            workbooks.append(
                WorkbookInfo(
                    name=wb.name,
                    fullname=wb.fullname,
                    sheets=sheets,
                )
            )

        instances.append(
            ExcelInstance(
                pid=app.pid,
                workbooks=workbooks,
            )
        )

    return ExcelEnvironment(instances=instances)


def resolve_workbook(pid: int, workbook_name: str) -> xw.Book:
    app = xw.apps[pid]

    for wb in app.books:
        if (
            wb.name.casefold() == workbook_name.casefold()
            or wb.fullname.casefold() == workbook_name.casefold()
        ):
            return wb

    raise ValueError(
        f"Workbook '{workbook_name}' not found in Excel PID {pid}"
    )


def resolve_sheet(wb: xw.Book, sheet_name: str) -> xw.Sheet:
    for sheet in wb.sheets:
        if sheet.name.casefold() == sheet_name.casefold():
            return sheet

    raise ValueError(
        f"Sheet '{sheet_name}' not found in '{wb.name}'"
    )


def inspect_sheet_data(sheet: xw.Sheet) -> SheetInspection:
    used = sheet.used_range
    header_row = 1
    last_col = used.last_cell.column
    columns = []

    for col in range(1, last_col + 1):
        header = sheet.range((header_row, col)).value

        if header is None or not str(header).strip():
            continue

        last_row = (
            sheet.range((sheet.cells.last_cell.row, col))
            .end("up")
            .row
        )

        last_cell = sheet.range((last_row, col))

        letter = (
            sheet.range((1, col))
            .get_address(
                row_absolute=False,
                column_absolute=False,
            )
            .removesuffix("1")
        )

        last_formula = last_cell.formula

        columns.append(
            ColumnInfo(
                name=str(header),
                letter=letter,
                index=col,
                last_filled_row=last_row,
                last_cell_address=last_cell.address.replace("$", ""),
                last_cell_formula=(
                    last_formula
                    if isinstance(last_formula, str)
                    and last_formula.startswith("=")
                    else None
                ),
            )
        )

    return SheetInspection(
        workbook=sheet.book.name,
        sheet=sheet.name,
        used_range=used.address,
        header_row=header_row,
        columns=columns,
    )
