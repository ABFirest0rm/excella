"""
The SheetBackend protocol: the one seam between Excella's logic and
"a real spreadsheet". Everything in excel.py/operations.py/tools.py
should talk to a SheetHandle, never to xlwings directly.

Two implementations live here:
- XlwingsBackend  -> talks to a real, live Excel via COM (Windows only)
- FakeBackend     -> an in-memory dict pretending to be a workbook,
                     used in tests so they run without Excel installed

Why a Protocol and not an abstract base class: callers only need
structural typing (duck typing with type checking), and FakeBackend
and XlwingsBackend otherwise share no implementation to inherit.
"""

from __future__ import annotations

from typing import Any, Protocol

from excella.schemas import ExcelEnvironment


class SheetHandle(Protocol):
    """A handle to one worksheet. Cell addresses are plain Excel
    strings like 'E14', never xlwings Range objects."""

    @property
    def name(self) -> str: ...

    @property
    def workbook_name(self) -> str: ...

    def used_range_address(self) -> str:
        """The address of the sheet's used range, e.g. 'A1:F15'."""
        ...

    def last_used_row(self) -> int:
        """Row number of the last used cell anywhere on the sheet."""
        ...

    def column_letter(self, column_index: int) -> str:
        """1-based column index -> letter(s), e.g. 1 -> 'A', 28 -> 'AB'."""
        ...

    def last_filled_row(self, column_index: int) -> int:
        """Starting from the sheet's last used row and scanning
        upward, the row of the first non-empty cell in this column.
        Mirrors xlwings' Range.end('up')."""
        ...

    def get_value(self, address: str) -> Any:
        """The calculated value at address. Raises nothing for
        Excel errors - use get_value_err_to_str for that."""
        ...

    def get_value_err_to_str(self, address: str) -> Any:
        """Like get_value, but an Excel error (#DIV/0!, #REF!, ...)
        comes back as that string instead of raising."""
        ...

    def get_formula(self, address: str) -> str | None:
        """The raw formula text if the cell holds one (starts with
        '='), else None - including when the cell holds a plain
        value or is empty."""
        ...

    def set_formula(self, address: str, formula: str) -> None:
        """Write a formula (or plain value) to address."""
        ...


class WorkbookHandle(Protocol):
    @property
    def name(self) -> str: ...


class SheetBackend(Protocol):
    """Discovers live Excel state and resolves workbooks/sheets by name."""

    def discover(self) -> ExcelEnvironment: ...

    def resolve_workbook(self, pid: int, workbook_name: str) -> WorkbookHandle: ...

    def resolve_sheet(
        self, workbook: WorkbookHandle, sheet_name: str
    ) -> SheetHandle: ...
