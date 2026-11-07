"""
XlwingsBackend: the real SheetBackend, talking to a live Excel
session via COM (xlwings). Windows only.

This is the ONLY module allowed to import xlwings. Every other
module (excel.py, operations.py, tools.py, ...) must go through
the SheetBackend/SheetHandle protocol in backend.py so it can be
tested with FakeBackend instead.
"""

from __future__ import annotations

from typing import Any

import xlwings as xw

from excella.fake_backend import column_letter
from excella.schemas import ExcelEnvironment, ExcelInstance, SheetInfo, WorkbookInfo

# What counts as an "Excel error" is a decision for the ChangeSet
# apply layer (Phase 1, next), not for the backend. The backend's
# job is just to hand back whatever get_value_err_to_str() returns.


class XlwingsSheetHandle:
    def __init__(self, sheet: xw.Sheet):
        self._sheet = sheet

    @property
    def name(self) -> str:
        return self._sheet.name

    @property
    def workbook_name(self) -> str:
        return self._sheet.book.name

    def used_range_address(self) -> str:
        return self._sheet.used_range.address.replace("$", "")

    def last_used_row(self) -> int:
        return self._sheet.used_range.last_cell.row

    def column_letter(self, column_index: int) -> str:
        return column_letter(column_index)

    def last_filled_row(self, column_index: int) -> int:
        bottom_row = self._sheet.cells.last_cell.row
        return self._sheet.range((bottom_row, column_index)).end("up").row

    def get_value(self, address: str) -> Any:
        return self._sheet.range(address).value

    def get_value_err_to_str(self, address: str) -> Any:
        return self._sheet.range(address).options(err_to_str=True).value

    def get_formula(self, address: str) -> str | None:
        formula = self._sheet.range(address).formula
        if isinstance(formula, str) and formula.startswith("="):
            return formula
        return None

    def set_formula(self, address: str, formula: str) -> None:
        self._sheet.range(address).formula = formula


class XlwingsWorkbookHandle:
    def __init__(self, book: xw.Book):
        self._book = book

    @property
    def name(self) -> str:
        return self._book.name


class XlwingsBackend:
    def discover(self) -> ExcelEnvironment:
        instances = []

        for app in xw.apps:
            workbooks = []

            for wb in app.books:
                active_name = wb.sheets.active.name
                sheets = [
                    SheetInfo(
                        name=sheet.name,
                        visible=(sheet.visible == -1 or sheet.visible is True),
                        is_active=(sheet.name == active_name),
                    )
                    for sheet in wb.sheets
                ]
                workbooks.append(
                    WorkbookInfo(name=wb.name, fullname=wb.fullname, sheets=sheets)
                )

            instances.append(ExcelInstance(pid=app.pid, workbooks=workbooks))

        return ExcelEnvironment(instances=instances)

    def resolve_workbook(self, pid: int, workbook_name: str) -> XlwingsWorkbookHandle:
        app = xw.apps[pid]

        for wb in app.books:
            if workbook_name.casefold() in (wb.name.casefold(), wb.fullname.casefold()):
                return XlwingsWorkbookHandle(wb)

        raise ValueError(f"Workbook '{workbook_name}' not found in Excel PID {pid}")

    def resolve_sheet(
        self, workbook: XlwingsWorkbookHandle, sheet_name: str
    ) -> XlwingsSheetHandle:
        for sheet in workbook._book.sheets:
            if sheet.name.casefold() == sheet_name.casefold():
                return XlwingsSheetHandle(sheet)

        raise ValueError(f"Sheet '{sheet_name}' not found in '{workbook.name}'")
