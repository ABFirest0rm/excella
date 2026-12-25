"""What each Excella write needs to remember, and how to put it back.

The tools call only ``record_cell_write``, ``record_column_fill`` and
``record_chart``. None of these ever raises: a history problem must not turn
a successful write into an error the model would retry.
"""

import pickle
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree

import xlwings as xw

from excella.excel.cell_snapshot import (
    XML_SPREADSHEET,
    CellSnapshot,
    capture_cell,
    restore_cell,
    single_cell_writes,
)
from excella.excel.sheet_fingerprint import fingerprint_sheet
from excella.excel.undo_target import UndoTarget
from excella.undo import (
    UndoBlockedError,
    UndoFailedError,
    UndoRecord,
    history,
)

PASTE_FORMATS = -4122


def _excel_message(exc: BaseException) -> str:
    info = getattr(exc, "excepinfo", None)
    return str(info[2] if info and info[2] else exc)


def _read(action: Callable[[], Any]) -> Any:
    """Run a check made before any change; a failure means "blocked"."""

    try:
        return action()
    except UndoBlockedError:
        raise
    except Exception as exc:
        raise UndoBlockedError(f"Could not check Excel: {_excel_message(exc)}") from exc


def _run_steps(steps: list[tuple[str, Callable]], unchanged: Callable[[], bool]) -> list:
    """Run restore steps, reporting exactly how far they got on failure."""

    done: list[str] = []
    results = []

    for name, step in steps:
        try:
            results.append(step())
        except Exception as exc:
            try:
                nothing_changed = unchanged()
            except Exception:  # noqa: BLE001 - unknown means assume changed
                nothing_changed = False

            if nothing_changed:
                raise UndoBlockedError(
                    f"Excel refused to {name}: {_excel_message(exc)}"
                ) from exc

            completed = ", ".join(done) or "none"
            raise UndoFailedError(
                f"Stopped while trying to {name}: {_excel_message(exc)} "
                f"(completed steps: {completed})."
            ) from exc

        done.append(name)

    return results


class Change:
    """One forward write: snapshot before, then decide what to remember."""

    def __init__(
        self,
        capture: Callable[[], Any],
        entry: Callable[[Any, Any], UndoRecord],
    ) -> None:
        self._capture = capture
        self._entry = entry
        self._succeeded = False
        self._finished = False
        self._problem: str | None = None
        history.begin("The last write")

        try:
            self._before = capture()
        except Exception as exc:  # noqa: BLE001
            self._before = None
            self._problem = _excel_message(exc)

    def distrust(self, problem: str) -> None:
        self._problem = problem

    def succeeded(self) -> None:
        self._succeeded = True

    def finish(self) -> None:
        if self._finished:
            return

        self._finished = True

        try:
            after = self._capture()

            if self._problem is None and after == self._before:
                history.unchanged()  # older history is still valid
                return

            if self._problem is not None:
                history.invalidate(f"The last change can't be undone: {self._problem}")
            elif not self._succeeded:
                history.invalidate("A write failed after changing the workbook.")
            else:
                record = self._entry(self._before, after)
                record.size = len(pickle.dumps((self._before, after)))
                history.record(record)

        except Exception as exc:  # noqa: BLE001
            history.invalidate(
                f"The last change can't be undone: {_excel_message(exc)}"
            )


# -- single cell --------------------------------------------------------------

def _require_unprotected(sheet) -> None:
    if sheet.api.ProtectContents:
        raise UndoBlockedError(f"Sheet {sheet.name} is protected.")


def record_cell_write(workbook_id: str, sheet, address: str) -> Change:
    def capture() -> CellSnapshot:
        return capture_cell(sheet.range(address))

    def entry(before: CellSnapshot, after: CellSnapshot) -> UndoRecord:
        target = UndoTarget.capture(workbook_id, sheet)
        place = f"{target.sheet_name}!{address}"

        def switch(expected: CellSnapshot, wanted: CellSnapshot) -> str | None:
            live = target.resolve()
            _read(lambda: _require_unprotected(live))
            cell = _read(lambda: live.range(address))

            if _read(lambda: capture_cell(cell)) != expected:
                raise UndoBlockedError(f"{place} was changed since then.")

            def write() -> str | None:
                with single_cell_writes(live) as contained:
                    if not contained and live.api.ListObjects.Count:
                        raise RuntimeError(
                            "table autofill could not be switched off"
                        )

                    return restore_cell(cell, wanted)

            return _run_steps(
                [(f"restore {place}", write)],
                lambda: capture_cell(cell) == expected,
            )[0]

        return UndoRecord(
            f"write to {place}",
            undo=lambda: switch(after, before),
            redo=lambda: switch(before, after),
        )

    return Change(capture, entry)


# -- appended lookup columns --------------------------------------------------

@dataclass
class ColumnState:
    contents: tuple  # formulas and constants, never calculated results
    number_formats: tuple
    header_style: tuple
    header_xml: str = field(compare=False, repr=False)
    widths: tuple = field(compare=False)
    conditional_formats: int = field(compare=False)


def _number_formats(target) -> tuple:
    columns = []

    for index in range(1, target.api.Columns.Count + 1):
        column = target.api.Columns(index)
        uniform = column.NumberFormat

        columns.append(
            uniform
            if uniform is not None
            else tuple(
                column.Cells(row).NumberFormat
                for row in range(1, column.Cells.Count + 1)
            )
        )

    return tuple(columns)


def _header(target):
    return target.api.Rows(1)


SS = "{urn:schemas-microsoft-com:office:spreadsheet}"


def _canonical(element) -> tuple:
    return (
        element.tag,
        tuple(sorted(element.attrib.items())),
        tuple(sorted(_canonical(child) for child in element)),
    )


def _header_style(xml: str, width: int) -> tuple:
    """How each header cell looks, independent of how Excel spells it.

    The same appearance can be written with different style IDs, or with the
    default values left out or spelled out, so raw XML cannot be compared.
    """

    root = ElementTree.fromstring(xml)
    styles = {
        style.get(f"{SS}ID"): {part.tag: _canonical(part) for part in style}
        for style in root.iter(f"{SS}Style")
    }
    default = styles.get("Default", {})

    def by_position(parent, tag: str) -> dict:
        found, position = {}, 0

        for child in parent.findall(f"{SS}{tag}") if parent is not None else []:
            position = int(child.get(f"{SS}Index", position + 1))

            for offset in range(int(child.get(f"{SS}Span", 0)) + 1):
                found[position + offset] = child

            position += int(child.get(f"{SS}Span", 0))

        return found

    table = root.find(f".//{SS}Table")
    columns = by_position(table, "Column")
    row = by_position(table, "Row").get(1)
    cells = by_position(row, "Cell")
    result = []

    for index in range(1, width + 1):
        style_id = next(
            (
                element.get(f"{SS}StyleID")
                for element in (cells.get(index), row, columns.get(index))
                if element is not None and element.get(f"{SS}StyleID")
            ),
            "Default",
        )
        merged = {**default, **styles.get(style_id, {})}
        result.append(tuple(sorted(merged.values())))

    return tuple(result)


def capture_columns(target) -> ColumnState:
    header = _header(target)
    xml = header.GetValue(XML_SPREADSHEET)

    return ColumnState(
        contents=target.api.Formula2,
        number_formats=_number_formats(target),
        header_style=_header_style(xml, target.api.Columns.Count),
        header_xml=xml,
        widths=tuple(
            target.api.Columns(i).ColumnWidth
            for i in range(1, target.api.Columns.Count + 1)
        ),
        conditional_formats=header.FormatConditions.Count,
    )


def _set_number_formats(target, formats: tuple) -> None:
    for index, value in enumerate(formats, start=1):
        column = target.api.Columns(index)

        if isinstance(value, tuple):
            for row, number_format in enumerate(value, start=1):
                column.Cells(row).NumberFormat = number_format
        else:
            column.NumberFormat = value


def _set_widths(target, current: tuple, expected: tuple, wanted: tuple) -> bool:
    """Restore widths the user has not resized. Returns True if any was kept."""

    kept = False

    for index, (now, was, new) in enumerate(zip(current, expected, wanted), start=1):
        column = target.api.Columns(index)

        if now == was:
            column.ColumnWidth = new
        else:
            column.ColumnWidth = now
            kept = True

    return kept


def _require_no_table(sheet) -> None:
    if sheet.api.ListObjects.Count > 0:
        raise UndoBlockedError(f"Sheet {sheet.name} now has a table.")


def _require_editable(sheet, target) -> None:
    _require_unprotected(sheet)

    if sheet.api.FilterMode:
        raise UndoBlockedError(f"Sheet {sheet.name} is filtered.")

    if target.api.MergeCells is not False or target.api.HasSpill is not False:
        raise UndoBlockedError(
            f"{sheet.name}!{target.address} now has merged cells or a spill."
        )


def _require_sources(book, sources: dict | None) -> None:
    """Redone formulas must still read the columns they were written for."""

    if not sources:
        return

    for source in (sources["key"], sources["match"], *sources["returns"]):
        cell = book.sheets[source["sheet_name"]].range(f"{source['column']}1")

        if cell.value != source["header"]:
            raise UndoBlockedError(
                f"Column {source['column']} on {source['sheet_name']} "
                "no longer has the same header."
            )


def record_column_fill(
    workbook_id: str,
    sheet,
    address: str,
    sources: dict | None,
) -> Change:
    def capture() -> ColumnState:
        return capture_columns(sheet.range(address))

    def entry(before: ColumnState, after: ColumnState) -> UndoRecord:
        target_sheet = UndoTarget.capture(workbook_id, sheet)
        place = f"{target_sheet.sheet_name}!{address.replace('$', '')}"
        state = {"after": after}

        def prepare(expected: ColumnState, what: str):
            live = target_sheet.resolve()
            target = _read(lambda: live.range(address))
            _read(lambda: _require_editable(live, target))
            current = _read(lambda: capture_columns(target))

            if current != expected:
                raise UndoBlockedError(f"{place} {what} since then.")

            return live, target, current

        def undo() -> str:
            expected = state["after"]
            live, target, current = prepare(expected, "was changed")
            _read(lambda: _require_no_table(live))
            header = _header(target)

            def restore_header() -> None:
                header.ClearFormats()
                header.SetValue(XML_SPREADSHEET, before.header_xml)

            kept = _run_steps(
                [
                    ("clear the new cells", target.api.ClearContents),
                    ("restore header formatting", restore_header),
                    ("restore number formats",
                     lambda: _set_number_formats(target, before.number_formats)),
                    ("restore column widths",
                     lambda: _set_widths(target, current.widths, expected.widths,
                                         before.widths)),
                    ("verify the result", lambda: _verify(target, before)),
                ],
                lambda: capture_columns(target) == expected,
            )[3]

            notes = ["Any formulas of yours that used these cells now see them empty."]

            if kept:
                notes.append("Column widths you changed were left alone.")

            if header.FormatConditions.Count != before.conditional_formats:
                notes.append("Conditional formatting on the headers could not be restored.")

            return " ".join(notes)

        def redo() -> str | None:
            expected = state["after"]
            live, target, current = prepare(before, "is no longer as undo left it")
            _read(lambda: _require_sources(live.book, sources))

            _read(lambda: _require_no_table(live))

            def write_contents() -> None:
                rows = expected.contents
                header = _header(target)
                header.Value2 = (tuple("'" + str(name) for name in rows[0]),)
                first = target.api.Cells(2, 1)
                last = target.api.Cells(len(rows), len(rows[0]))
                live.api.Range(first, last).Formula2 = rows[1:]

            def copy_header_format() -> None:
                column = target.column

                if column > 1:
                    live.cells(1, column - 1).api.Copy()

                    try:
                        _header(target).PasteSpecial(Paste=PASTE_FORMATS)
                    finally:
                        live.book.app.api.CutCopyMode = False

            _run_steps(
                [
                    ("set number formats",
                     lambda: _set_number_formats(target, expected.number_formats)),
                    ("write the columns", write_contents),
                    ("format the headers", copy_header_format),
                    ("restore column widths",
                     lambda: _set_widths(target, current.widths, before.widths,
                                         expected.widths)),
                    ("recalculate", live.api.Calculate),
                    ("verify the result",
                     lambda: _verify_contents(target, expected)),
                ],
                lambda: capture_columns(target) == before,
            )

            # The next undo must compare against what is there now.
            state["after"] = _read(lambda: capture_columns(target))
            return None

        return UndoRecord(f"added columns at {place}", undo=undo, redo=redo)

    return Change(capture, entry)


def _verify_contents(target, wanted: ColumnState) -> None:
    if target.api.Formula2 != wanted.contents:
        raise RuntimeError("the cells do not match what was expected")


def _verify(target, wanted: ColumnState) -> None:
    _verify_contents(target, wanted)

    if _number_formats(target) != wanted.number_formats:
        raise RuntimeError("the number formats do not match what was expected")


# -- charts -------------------------------------------------------------------

def _chart_fingerprint(chart_object) -> tuple:
    """Enough to notice that the user moved, resized or edited the chart.

    Cell anchors, not points, so that resizing a column is not a "move".
    """

    chart = chart_object.Chart
    series = chart.SeriesCollection()

    return (
        chart.ChartType,
        chart.ChartTitle.Text if chart.HasTitle else None,
        chart.HasLegend,
        chart.ChartStyle,
        tuple(
            (series.Item(i).Formula, series.Item(i).Format.Fill.ForeColor.RGB)
            for i in range(1, series.Count + 1)
        ),
        chart_object.TopLeftCell.Address,
        chart_object.BottomRightCell.Address,
    )


def _find_chart(sheet, name: str):
    charts = sheet.api.ChartObjects()

    for index in range(1, charts.Count + 1):
        if charts.Item(index).Name == name:
            return charts.Item(index)

    raise UndoBlockedError(f"The chart on {sheet.name} no longer exists.")


def _delete_sheet(sheet) -> None:
    app = sheet.book.app.api
    alerts = app.DisplayAlerts
    app.DisplayAlerts = False

    try:
        sheet.api.Delete()
    finally:
        app.DisplayAlerts = alerts


def _require_untouched_sheet(sheet, baseline: tuple | None, problem: str) -> None:
    """Everything that must hold before a sheet Excella created is deleted."""

    name = sheet.name
    book = sheet.book

    if baseline is None:
        raise UndoBlockedError(
            f"Sheet {name} could not be checked when it was created ({problem}), "
            "so Excella won't delete it."
        )

    if book.api.ProtectStructure:
        raise UndoBlockedError("The workbook structure is protected.")

    if not any(s.api.Visible == -1 for s in book.sheets if s.name != name):
        raise UndoBlockedError(f"Sheet {name} is the only visible sheet.")

    content, references = fingerprint_sheet(book, name)

    if references:
        raise UndoBlockedError(
            f"Something else in the workbook refers to sheet {name}, so it was "
            "not deleted."
        )

    if content != baseline:
        raise UndoBlockedError(
            f"Sheet {name} or its chart was changed since Excella created it, "
            "so it was not deleted."
        )


def record_chart(
    workbook_id: str,
    source_sheet_name: str,
    result: dict,
    details: dict,
    redraw: Callable[[], dict],
) -> None:
    """``redraw()`` rechecks the workbook and draws the same chart again.

    ``details`` is the chart plan; it only counts towards the size budget.
    """

    try:
        pid, workbook_name = workbook_id.split(":", 1)
        book = xw.apps[int(pid)].books[workbook_name]
        target = UndoTarget.capture(workbook_id, book.sheets[source_sheet_name])

        sheet_name = result["sheet_name"]
        own_sheet = result["new_sheet_created"]
        state: dict[str, Any] = {}

        def remember(book, chart_name: str) -> None:
            state["name"] = chart_name
            state["chart"] = state["sheet"] = None
            state["problem"] = ""

            if not own_sheet:
                state["chart"] = _chart_fingerprint(
                    _find_chart(book.sheets[sheet_name], chart_name)
                )
                return

            try:
                state["sheet"], _ = fingerprint_sheet(book, sheet_name)
            except Exception as exc:  # noqa: BLE001 - undo will refuse
                state["problem"] = str(exc)

        remember(book, result["chart_name"])

        def undo() -> str | None:
            source = target.resolve()
            sheet = _read(lambda: source.book.sheets[sheet_name])

            if own_sheet:
                # One deletion removes the sheet and its chart together.
                _read(lambda: _require_untouched_sheet(
                    sheet, state["sheet"], state["problem"]
                ))
                _run_steps(
                    [("delete the chart sheet", lambda: _delete_sheet(sheet))],
                    lambda: sheet_name in [s.name for s in source.book.sheets],
                )
                return None

            if _read(lambda: sheet.api.ProtectDrawingObjects):
                raise UndoBlockedError(f"Sheet {sheet.name} is protected.")

            chart = _read(lambda: _find_chart(sheet, state["name"]))

            if _read(lambda: _chart_fingerprint(chart)) != state["chart"]:
                raise UndoBlockedError("The chart was moved or edited since then.")

            count = _read(lambda: sheet.api.ChartObjects().Count)
            _run_steps(
                [("delete the chart", chart.Delete)],
                lambda: sheet.api.ChartObjects().Count == count,
            )
            return None

        def redo() -> str | None:
            source = target.resolve()
            outcome = redraw()

            if outcome["status"] != "success":
                reason = str(outcome.get("message") or outcome.get("reason"))

                if outcome.get("workbook_may_be_modified"):
                    raise UndoFailedError(f"The chart was not recreated: {reason}")

                raise UndoBlockedError(f"The chart can't be recreated: {reason}")

            remember(source.book, outcome["chart_name"])
            return None

        place = f"{sheet_name}!{result['address'].replace('$', '')}"
        size = len(pickle.dumps((details, state)))
        def warning() -> str:
            return (
                f'Undo removes chart "{state["name"]}" on sheet {sheet_name} in '
                f"workbook {workbook_name}. Any styling or other edits made to "
                "the chart since Excella drew it are removed with it, and some "
                "of them can't be detected."
            )

        history.record(UndoRecord(
            f"chart at {place}",
            undo=undo,
            redo=redo,
            size=size,
            # A chart sheet of Excella's own is compared in full instead.
            confirm=None if own_sheet else warning,
        ))

    except Exception as exc:  # noqa: BLE001
        history.invalidate(f"The chart can't be undone: {_excel_message(exc)}")
