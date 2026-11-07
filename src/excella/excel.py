"""
Sheet inspection logic. Deliberately backend-agnostic: everything
here works through the SheetHandle protocol (backend.py), so it
runs against FakeBackend in tests or XlwingsBackend against a real
live workbook, with no code change.

Discovery and resolution (finding workbooks/sheets by name) live on
the backend itself (XlwingsBackend.discover/resolve_workbook/
resolve_sheet, or FakeBackend's equivalents) since those operations
are inherently backend-specific.
"""

from __future__ import annotations

import re

from excella.backend import SheetHandle
from excella.schemas import ColumnInfo, SheetInspection

_LAST_COLUMN_RE = re.compile(r"([A-Za-z]{1,3})\d+$")


def _last_column_letter(used_range_address: str) -> str:
    """'A1' -> 'A', 'A1:F15' -> 'F'."""
    last_ref = used_range_address.split(":")[-1]
    match = _LAST_COLUMN_RE.search(last_ref)
    if match is None:
        raise ValueError(f"Cannot parse column from address: {used_range_address!r}")
    return match.group(1).upper()


def _column_letter_to_index(letter: str) -> int:
    index = 0
    for char in letter.upper():
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index


def inspect_sheet_data(sheet: SheetHandle) -> SheetInspection:
    header_row = 1
    used_address = sheet.used_range_address()
    last_col = _column_letter_to_index(_last_column_letter(used_address))

    columns = []

    for col in range(1, last_col + 1):
        letter = sheet.column_letter(col)
        header = sheet.get_value(f"{letter}{header_row}")

        if header is None or not str(header).strip():
            continue

        last_row = sheet.last_filled_row(col)
        last_address = f"{letter}{last_row}"

        columns.append(
            ColumnInfo(
                name=str(header),
                letter=letter,
                index=col,
                last_filled_row=last_row,
                last_cell_address=last_address,
                last_cell_formula=sheet.get_formula(last_address),
            )
        )

    return SheetInspection(
        workbook=sheet.workbook_name,
        sheet=sheet.name,
        used_range=used_address,
        header_row=header_row,
        columns=columns,
    )
