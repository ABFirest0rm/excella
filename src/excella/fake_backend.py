"""
FakeBackend: an in-memory SheetBackend for tests. No Excel, no COM,
runs on any OS. A "sheet" is just a dict of {address: (value, formula)}.

Keep this backend's behavior matching XlwingsBackend's *semantics*
exactly (e.g. what counts as "empty", how last_filled_row scans),
not just its interface - tests here are only useful if FakeBackend
reflects real Excel quirks.
"""

from __future__ import annotations

import re
from typing import Any

from excella.schemas import ExcelEnvironment, ExcelInstance, SheetInfo, WorkbookInfo

_ADDRESS_RE = re.compile(r"^([A-Za-z]{1,3})([1-9]\d*)$")


def _parse_address(address: str) -> tuple[str, int]:
    match = _ADDRESS_RE.fullmatch(address)
    if match is None:
        raise ValueError(f"Invalid cell address: {address!r}")
    return match.group(1).upper(), int(match.group(2))


def _column_index(letter: str) -> int:
    """'A' -> 1, 'Z' -> 26, 'AA' -> 27, ..."""
    index = 0
    for char in letter.upper():
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index


def column_letter(index: int) -> str:
    """1 -> 'A', 26 -> 'Z', 27 -> 'AA', ..."""
    letters = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


class FakeCell:
    """One cell: a formula (if any) and the value Excel would show."""

    __slots__ = ("formula", "value")

    def __init__(self, value: Any = None, formula: str | None = None):
        self.value = value
        self.formula = formula


class FakeSheetHandle:
    def __init__(self, workbook_name: str, sheet_name: str):
        self._workbook_name = workbook_name
        self._sheet_name = sheet_name
        self.cells: dict[tuple[str, int], FakeCell] = {}

    @property
    def name(self) -> str:
        return self._sheet_name

    @property
    def workbook_name(self) -> str:
        return self._workbook_name

    # --- test setup helpers (not part of SheetBackend) -------------

    def seed_value(self, address: str, value: Any) -> None:
        """Set a plain value, as if typed in by a human."""
        col, row = _parse_address(address)
        self.cells[(col, row)] = FakeCell(value=value, formula=None)

    def seed_formula(self, address: str, formula: str, value: Any) -> None:
        """Set a formula and the value it would calculate to.
        FakeBackend never evaluates formulas - the test supplies
        the result, same as Excel would."""
        col, row = _parse_address(address)
        self.cells[(col, row)] = FakeCell(value=value, formula=formula)

    # --- SheetHandle protocol ---------------------------------------

    def _max_used_row(self) -> int:
        rows = [row for _, row in self.cells if self.cells[(_, row)].value not in (None, "")]
        return max(rows, default=0)

    def _max_used_col_index(self) -> int:
        cols = [
            _column_index(col)
            for col, _ in self.cells
            if self.cells[(col, _)].value not in (None, "")
        ]
        return max(cols, default=0)

    def used_range_address(self) -> str:
        last_row = self._max_used_row()
        last_col = self._max_used_col_index()
        if last_row == 0 or last_col == 0:
            return "A1"
        return f"A1:{column_letter(last_col)}{last_row}"

    def last_used_row(self) -> int:
        return self._max_used_row()

    def column_letter(self, column_index: int) -> str:
        return column_letter(column_index)

    def last_filled_row(self, column_index: int) -> int:
        """Scan upward from the sheet's last used row, same as
        xlwings' Range.end('up'), and return the first non-empty
        row in this column (or row 1 if the whole column is empty
        below the header, matching Excel's own end('up') behavior
        of landing on row 1 when nothing is found)."""
        letter = column_letter(column_index)
        bottom = self.last_used_row()
        for row in range(bottom, 0, -1):
            cell = self.cells.get((letter, row))
            if cell is not None and cell.value not in (None, ""):
                return row
        return 1

    def get_value(self, address: str) -> Any:
        col, row = _parse_address(address)
        cell = self.cells.get((col, row))
        return None if cell is None else cell.value

    def get_value_err_to_str(self, address: str) -> Any:
        # Fake cells already store Excel errors as plain strings
        # (e.g. seed_formula(..., value="#DIV/0!")), so this is
        # identical to get_value for the fake backend.
        return self.get_value(address)

    def get_formula(self, address: str) -> str | None:
        col, row = _parse_address(address)
        cell = self.cells.get((col, row))
        if cell is None or cell.formula is None:
            return None
        return cell.formula

    def set_formula(self, address: str, formula: str) -> None:
        col, row = _parse_address(address)
        # FakeBackend doesn't evaluate formulas; tests that care about
        # the resulting value should seed it via seed_formula up front,
        # or check .formula rather than .value after a write.
        self.cells[(col, row)] = FakeCell(value=None, formula=formula)


class FakeWorkbookHandle:
    def __init__(self, name: str):
        self._name = name
        self.sheets: dict[str, FakeSheetHandle] = {}

    @property
    def name(self) -> str:
        return self._name

    def add_sheet(self, sheet_name: str) -> FakeSheetHandle:
        sheet = FakeSheetHandle(self._name, sheet_name)
        self.sheets[sheet_name] = sheet
        return sheet


class FakeBackend:
    """A SheetBackend backed by an in-memory dict of workbooks.
    pid is unused but kept in the signature to match SheetBackend."""

    def __init__(self):
        self.workbooks: dict[str, FakeWorkbookHandle] = {}

    def add_workbook(self, name: str) -> FakeWorkbookHandle:
        wb = FakeWorkbookHandle(name)
        self.workbooks[name] = wb
        return wb

    def discover(self) -> ExcelEnvironment:
        workbooks = [
            WorkbookInfo(
                name=wb.name,
                fullname=wb.name,
                sheets=[
                    SheetInfo(name=s.name, visible=True, is_active=False)
                    for s in wb.sheets.values()
                ],
            )
            for wb in self.workbooks.values()
        ]
        return ExcelEnvironment(instances=[ExcelInstance(pid=0, workbooks=workbooks)])

    def resolve_workbook(self, pid: int, workbook_name: str) -> FakeWorkbookHandle:
        for wb in self.workbooks.values():
            if wb.name.casefold() == workbook_name.casefold():
                return wb
        raise ValueError(f"Workbook '{workbook_name}' not found")

    def resolve_sheet(
        self, workbook: FakeWorkbookHandle, sheet_name: str
    ) -> FakeSheetHandle:
        for name, sheet in workbook.sheets.items():
            if name.casefold() == sheet_name.casefold():
                return sheet
        raise ValueError(f"Sheet '{sheet_name}' not found in '{workbook.name}'")
