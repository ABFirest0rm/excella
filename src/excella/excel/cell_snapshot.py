"""Exact capture and restore of one cell's content and number format."""

import logging
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Any, Literal

from excella.excel.errors import (
    EXCEL_ERROR_LABELS,
    ExcelError,
    decode_excel_error,
    is_excel_error,
)

logger = logging.getLogger(__name__)

XML_SPREADSHEET = 11  # xlRangeValueXMLSpreadsheet
MAX_ARRAY_FORMULA = 255  # longest text the FormulaArray property accepts

Kind = Literal[
    "blank", "spill", "formula", "array", "error", "text", "number", "boolean"
]


@dataclass(frozen=True)
class CellSnapshot:
    kind: Kind
    content: str | int | float | bool | None
    number_format: str
    merge_area: str | None = None
    # Only for long array formulas, which can only be restored from XML.
    xml: str | None = field(default=None, compare=False, repr=False)


def capture_cell(cell) -> CellSnapshot:
    api = cell.api
    number_format = api.NumberFormat
    merge_area = api.MergeArea.Address if api.MergeCells else None

    def snapshot(kind: Kind, content, xml=None) -> CellSnapshot:
        return CellSnapshot(kind, content, number_format, merge_area, xml)

    if api.HasArray:
        formula = api.Formula2

        if api.CurrentArray.Count > 1:
            # One cell of a larger array. Excel ignores writes to it, so
            # this is only ever compared, never restored.
            return snapshot("array", f"{api.CurrentArray.Address}|{formula}")

        xml = (
            api.GetValue(XML_SPREADSHEET)
            if len(formula) > MAX_ARRAY_FORMULA
            else None
        )
        return snapshot("array", formula, xml)

    if api.HasFormula:
        return snapshot("formula", api.Formula2)

    # A cell filled by another cell's spill has no content of its own.
    if api.HasSpill:
        return snapshot("spill", api.SpillParent.Address)

    value = api.Value2

    if value is None:
        return snapshot("blank", None)

    if isinstance(value, bool):
        return snapshot("boolean", value)

    if isinstance(value, str):
        return snapshot("text", value)

    if is_excel_error(value):
        error = decode_excel_error(value)

        if error is None:
            raise ValueError("Unrecognised Excel error constant")

        return snapshot("error", EXCEL_ERROR_LABELS[error])

    if isinstance(value, (int, float)):
        return snapshot("number", value)

    raise ValueError("Unsupported cell content")


def restore_cell(cell, snapshot: CellSnapshot) -> str | None:
    """Put ``snapshot`` back. Returns a sentence if Excel shows it differently.

    Raises if the cell does not end up as captured.
    """

    api = cell.api

    if snapshot.kind in ("blank", "spill"):
        # Unlike ClearContents, this also works on a merged cell.
        api.Formula2 = ""

    else:
        api.NumberFormat = "General"

        if snapshot.kind == "formula":
            api.Formula2 = snapshot.content

        elif snapshot.kind == "array":
            if snapshot.xml is None:
                api.FormulaArray = snapshot.content
            else:
                api.SetValue(XML_SPREADSHEET, snapshot.xml)

        elif snapshot.kind == "text":
            api.Value2 = "'" + str(snapshot.content)

        else:
            # Excel reads an error label such as "#N/A" back as the error.
            api.Value2 = snapshot.content

    api.NumberFormat = snapshot.number_format

    current = capture_cell(cell)

    if snapshot.kind == "spill" and current.kind == "blank":
        return "The cell is empty because its spill formula no longer fills it."

    if current != snapshot:
        raise RuntimeError("Cell restoration verification failed")

    if snapshot.kind == "formula" and decode_excel_error(api.Value2) == ExcelError.SPILL:
        return (
            "The formula is back, but Excel shows #SPILL! because its spill "
            "range is occupied."
        )

    return None


def ignored_write_reason(cell) -> str | None:
    """Why Excel would silently ignore a write to this cell, if it would."""

    api = cell.api

    if api.MergeCells and api.MergeArea.Cells(1, 1).Address != api.Address:
        return (
            f"This cell is hidden inside merged cells {api.MergeArea.Address}. "
            "Write to the top-left cell instead."
        )

    if api.HasArray and api.CurrentArray.Count > 1:
        return (
            f"This cell is part of the array formula {api.CurrentArray.Address}, "
            "which Excel only lets you change as a whole."
        )

    return None


@contextmanager
def single_cell_writes(sheet) -> Iterator[bool]:
    """Stop Excel filling or growing a table when one cell is written.

    Writing into a table column can otherwise fill the whole column, and
    writing beside a table can enlarge it. The user's settings are restored.
    Yields False if the settings could not be switched off.
    """

    auto_correct: Any = None
    saved = None
    disabled = False

    try:
        auto_correct = sheet.book.app.api.AutoCorrect
        saved = (
            auto_correct.AutoExpandListRange,
            auto_correct.AutoFillFormulasInLists,
        )
        auto_correct.AutoExpandListRange = False
        auto_correct.AutoFillFormulasInLists = False
        disabled = not (
            auto_correct.AutoExpandListRange
            or auto_correct.AutoFillFormulasInLists
        )
    except Exception:  # noqa: BLE001 - the write itself must still happen
        pass

    try:
        yield disabled
    finally:
        if saved is not None:
            # Failing here must not turn a successful write into an error.
            try:
                (
                    auto_correct.AutoExpandListRange,
                    auto_correct.AutoFillFormulasInLists,
                ) = saved
            except Exception:  # noqa: BLE001
                logger.warning("Could not restore Excel's table AutoCorrect settings")
