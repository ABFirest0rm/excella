"""Undo and redo of the real tools, through the real approval graph.

Live Excel, temporary workbooks, scripted model (no Gemini).
"""

import itertools
import tempfile
from contextlib import contextmanager

import pytest
import xlwings as xw
from langgraph.types import Command

import excella.excel.sheet_fingerprint as sheet_fingerprint
import excella.excel.undo_actions as actions
import excella.tools.cells as cells
from excella.excel.cell_snapshot import capture_cell
from excella.tools.cells import write_cell
from excella.tools.charts import create_chart
from excella.tools.lookups import add_lookup_columns, plan_lookup
from excella.undo import UndoBlockedError, UndoFailedError, history
from fakes import last_tool_result, run_tool_in_agent_graph

pytestmark = pytest.mark.excel

_threads = itertools.count()

PRODUCTS = [["Product ID", "Product Name", "Stock"],
            ["P1", "Keyboard", 120], ["P2", "Mouse", 200]]
ORDERS = [["Order ID", "Product ID"], [1, "P1"], [2, "P2"]]


@pytest.fixture
def book(new_workbook):
    book, workbook_id = new_workbook(
        {"Orders": ORDERS, "Products": PRODUCTS}, save_as="undo.xlsx"
    )
    book.wid = workbook_id
    return book


def run(tool, args, *, approve=True):
    graph, config, state = run_tool_in_agent_graph(
        tool, args, thread_id=f"undo-{next(_threads)}"
    )

    if "__interrupt__" in state:
        state = graph.invoke(Command(resume=approve), config)

    return last_tool_result(state)


def write(book, address, value, *, sheet="Orders", approve=True):
    return run(write_cell, {
        "workbook_id": book.wid, "sheet_name": sheet,
        "cell_address": address, "value": value,
    }, approve=approve)


def add_columns(book):
    plan = plan_lookup.invoke({
        "workbook_id": book.wid, "sheet_name": "Products",
        "lookup_column_index": 1, "expected_lookup_header": "Product ID",
        "return_column_indices": [2, 3],
        "expected_return_headers": ["Product Name", "Stock"],
    })
    return run(add_lookup_columns, {
        "plan": plan, "destination_workbook_id": book.wid,
        "destination_sheet_name": "Orders", "key_column_index": 2,
        "expected_key_header": "Product ID",
    })


def add_chart(book, **extra):
    return run(create_chart, {
        "workbook_id": book.wid, "sheet_name": "Products",
        "chart_type": "column", "category_column_index": 2,
        "expected_category_header": "Product Name",
        "series_column_indices": [3], "expected_series_headers": ["Stock"],
        **extra,
    })


def cell(book, address, sheet="Orders"):
    return book.sheets[sheet].range(address)


def chart_count(book, sheet="Products"):
    return book.sheets[sheet].api.ChartObjects().Count


# -- single cells -------------------------------------------------------------

def test_empty_cell_undo_redo_repeatedly(book):
    assert write(book, "E5", 42)["status"] == "success"

    for _ in range(3):
        history.undo()
        assert cell(book, "E5").value is None
        history.redo()
        assert cell(book, "E5").value == 42


@pytest.mark.parametrize("original", ["'00123", "=1+1", "#N/A", 7])
def test_approved_overwrite_records_exactly_once(book, original):
    cell(book, "E5").api.Formula2 = original
    before = capture_cell(cell(book, "E5"))

    write(book, "E5", "replacement")

    assert len(history.undo_stack) == 1  # the tool re-ran after approval
    history.undo()
    assert capture_cell(cell(book, "E5")) == before
    history.redo()
    assert cell(book, "E5").value == "replacement"


def test_rejected_and_unchanged_writes_keep_history(book):
    write(book, "E5", 1)

    write(book, "E5", 2, approve=False)
    write(book, "E5", 1)

    assert len(history.undo_stack) == 1
    assert not history.redo_stack


def test_later_edit_blocks_undo_until_it_is_reverted(book):
    write(book, "E5", 1)
    cell(book, "E5").value = 99

    with pytest.raises(UndoBlockedError, match="changed"):
        history.undo()

    assert cell(book, "E5").value == 99
    cell(book, "E5").value = 1
    history.undo()
    assert cell(book, "E5").value is None


def test_later_edit_blocks_redo(book):
    write(book, "E5", 1)
    history.undo()
    cell(book, "E5").value = "mine"

    with pytest.raises(UndoBlockedError):
        history.redo()

    assert cell(book, "E5").value == "mine"


def test_later_format_change_blocks_undo(book):
    write(book, "E5", 1)
    cell(book, "E5").api.NumberFormat = "0.00"

    with pytest.raises(UndoBlockedError):
        history.undo()


def test_merged_cell_overwrite(book):
    cell(book, "E5").value = "title"
    cell(book, "E5:F5").api.Merge()

    write(book, "E5", "new")
    history.undo()

    assert cell(book, "E5").value == "title"
    assert cell(book, "E5").api.MergeArea.Address == "$E$5:$F$5"


@pytest.mark.parametrize("address", ["F5", "H2"], ids=["hidden-merged", "array-member"])
def test_write_excel_would_ignore_is_reported(book, address):
    cell(book, "E5:F5").api.Merge()
    cell(book, "H1:H2").api.FormulaArray = "=ROW(A1:A2)"
    write(book, "E9", 1)

    result = write(book, address, 5)

    assert result["status"] == "error"
    assert result["reason"] == "write_would_be_ignored"
    assert [e.description for e in history.undo_stack] == ["write to Orders!E9"]


def approval(book, address, value):
    graph, config, state = run_tool_in_agent_graph(write_cell, {
        "workbook_id": book.wid, "sheet_name": "Orders",
        "cell_address": address, "value": value,
    }, thread_id=f"undo-{next(_threads)}")
    return graph, config, state


def test_merge_added_during_approval_cancels(book):
    cell(book, "F5").value = "old"
    graph, config, _ = approval(book, "F5", "new")
    book.app.api.DisplayAlerts = False
    cell(book, "E5").value = "title"
    cell(book, "E5:F5").api.Merge()

    result = last_tool_result(graph.invoke(Command(resume=True), config))

    assert result["status"] == "cancelled"
    assert not history.undo_stack


@pytest.mark.parametrize(
    "label", ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"]
)
def test_overwriting_an_error_constant_needs_approval(book, label):
    cell(book, "E5").api.Value2 = label

    _, _, state = approval(book, "E5", 1)

    request = state["__interrupt__"][0].value
    assert request["existing_formula"] == label
    assert cell(book, "E5").formula == label


def test_error_changed_during_approval_cancels(book):
    cell(book, "E5").api.Value2 = "#N/A"
    graph, config, _ = approval(book, "E5", 1)
    cell(book, "E5").api.Value2 = "#REF!"

    result = last_tool_result(graph.invoke(Command(resume=True), config))

    assert result["status"] == "cancelled"
    assert cell(book, "E5").formula == "#REF!"


@contextmanager
def autofill_stuck_on(sheet):
    yield False


def test_table_sheet_is_not_written_without_protection(book, monkeypatch):
    sheet = book.sheets["Orders"]
    sheet.api.ListObjects.Add(1, sheet.range("A1:B3").api, None, 1)
    monkeypatch.setattr(cells, "single_cell_writes", autofill_stuck_on)

    result = write(book, "H5", 1)

    assert result["reason"] == "table_protection_unavailable"
    assert cell(book, "H5").value is None
    assert not history.undo_stack and history.lost_reason is None


def test_table_sheet_is_not_restored_without_protection(book, monkeypatch):
    sheet = book.sheets["Orders"]
    write(book, "H5", 1)
    sheet.api.ListObjects.Add(1, sheet.range("A1:B3").api, None, 1)
    monkeypatch.setattr(actions, "single_cell_writes", autofill_stuck_on)

    with pytest.raises(UndoBlockedError, match="autofill"):
        history.undo()

    assert cell(book, "H5").value == 1 and len(history.undo_stack) == 1


def test_table_on_the_sheet_blocks_lookup_undo(book):
    add_columns(book)
    sheet = book.sheets["Orders"]
    sheet.api.ListObjects.Add(1, sheet.range("A1:B3").api, None, 1)

    with pytest.raises(UndoBlockedError, match="table"):
        history.undo()

    assert cell(book, "C1").value == "Product Name"


@pytest.mark.parametrize("stage", ["write", "after-snapshot"])
def test_interrupted_write_is_never_skipped_over(book, monkeypatch, stage):
    write(book, "E4", 1)
    original = actions.capture_cell
    calls = []

    def capture(target):
        calls.append(1)

        if stage == "after-snapshot" and len(calls) > 1:
            raise KeyboardInterrupt

        return original(target)

    def interrupted(self, value):
        raise KeyboardInterrupt

    monkeypatch.setattr(actions, "capture_cell", capture)

    if stage == "write":
        monkeypatch.setattr(xw.Range, "value", property(xw.Range.value.fget, interrupted))

    with pytest.raises(KeyboardInterrupt):
        write(book, "E5", 2)

    monkeypatch.undo()

    if stage == "after-snapshot":
        assert cell(book, "E5").value == 2
        assert history.undo() is None
        assert "interrupted" in history.lost_reason
        assert cell(book, "E4").value == 1
    else:
        # Nothing was written, so the older entry is still the latest change.
        assert cell(book, "E5").value is None
        assert history.undo() == "write to Orders!E4"


def test_overwriting_an_array_formula(book):
    cell(book, "E5").api.FormulaArray = "=SUM(1,2)"

    write(book, "E5", 8)
    history.undo()

    assert cell(book, "E5").api.HasArray is True
    assert cell(book, "E5").value == 3


def test_overwriting_inside_a_spill(book):
    cell(book, "E1").api.Formula2 = "=SEQUENCE(3)"

    write(book, "E2", 9)
    history.undo()
    assert cell(book, "E2").value == 2

    history.redo()
    assert cell(book, "E2").value == 9


def test_restored_spill_parent_reports_a_blocked_range(book):
    cell(book, "E1").api.Formula2 = "=SEQUENCE(3)"
    write(book, "E1", 5)
    cell(book, "E2").value = "mine"

    message = history.undo()

    assert "#SPILL!" in message
    assert cell(book, "E2").value == "mine"


def test_table_writes_stay_in_one_cell(book, excel_app):
    sheet = book.sheets["Orders"]
    sheet.api.ListObjects.Add(1, sheet.range("A1:C3").api, None, 1)
    settings = excel_app.api.AutoCorrect
    before = (settings.AutoExpandListRange, settings.AutoFillFormulasInLists)

    write(book, "C2", "=1+1")  # would fill the column
    write(book, "D2", 1)  # would widen the table

    assert cell(book, "C3").formula == ""
    assert sheet.api.ListObjects(1).ListColumns.Count == 3
    assert (settings.AutoExpandListRange, settings.AutoFillFormulasInLists) == before

    history.undo()
    history.undo()
    assert cell(book, "C2").formula == cell(book, "D2").formula == ""


def test_protected_sheet_blocks_undo_and_keeps_history(book):
    write(book, "E5", 1)
    book.sheets["Orders"].api.Protect()

    try:
        with pytest.raises(UndoBlockedError, match="protected"):
            history.undo()

        assert len(history.undo_stack) == 1
    finally:
        book.sheets["Orders"].api.Unprotect()


def test_failed_write_that_changed_nothing_keeps_history(book):
    write(book, "E5", 1)
    book.sheets["Orders"].api.Protect()

    try:
        assert write(book, "E6", 2)["status"] == "error"
        assert len(history.undo_stack) == 1
    finally:
        book.sheets["Orders"].api.Unprotect()


@pytest.mark.parametrize("sheet", ["Orders"])
def test_renamed_sheet_blocks_undo(book, sheet):
    write(book, "E5", 1)
    book.sheets[sheet].name = "Renamed"

    with pytest.raises(UndoBlockedError):
        history.undo()


def test_capture_failure_does_not_fail_the_write(book, monkeypatch):
    write(book, "E4", 1)

    def broken(_):
        raise ValueError("no snapshot")

    monkeypatch.setattr(actions, "capture_cell", broken)

    assert write(book, "E5", 2)["status"] == "success"
    assert cell(book, "E5").value == 2
    assert history.undo() is None  # the older write must not be undone instead
    assert "can't be undone" in history.lost_reason


def test_restore_that_fails_partway_is_reported(book, monkeypatch):
    write(book, "E5", 1)

    def half_done(target, snapshot):
        target.value = "half"
        raise RuntimeError("Excel went away")

    monkeypatch.setattr(actions, "restore_cell", half_done)

    with pytest.raises(UndoFailedError, match="Excel went away"):
        history.undo()

    assert not history.undo_stack and not history.redo_stack


# -- lookup columns -----------------------------------------------------------

def orders_state(book):
    sheet = book.sheets["Orders"]
    return [
        (c.api.Formula2, c.api.NumberFormat, c.api.Interior.ColorIndex,
         c.api.Font.Bold, c.column_width)
        for c in sheet.range("C1:D3")
    ]


@pytest.fixture
def styled(book):
    """Formatting on the empty destination, which undo must bring back."""

    sheet = book.sheets["Orders"]
    sheet.range("A1:B1").api.Font.Bold = True
    sheet.range("B1").api.Interior.Color = 255
    sheet.range("C1").api.Interior.Color = 65535
    sheet.range("C2").api.NumberFormat = "0.00"
    sheet.range("C1").column_width = 4
    return book


def test_lookup_undo_redo_restores_formats_and_widths(styled):
    empty = orders_state(styled)

    assert add_columns(styled)["status"] == "success"
    filled = orders_state(styled)

    for _ in range(3):
        history.undo()
        assert orders_state(styled) == empty
        history.redo()
        assert orders_state(styled) == filled

    assert cell(styled, "C2").value == "Keyboard"


@pytest.mark.parametrize("edit", [
    lambda s: setattr(s.range("C2"), "value", "mine"),
    lambda s: setattr(s.range("D1"), "value", "Renamed"),
    lambda s: setattr(s.range("C2").api, "NumberFormat", "@"),
    lambda s: setattr(s.range("C1").api.Interior, "Color", 123),
], ids=["value", "header", "number-format", "header-style"])
def test_later_edit_blocks_lookup_undo(book, edit):
    add_columns(book)
    edit(book.sheets["Orders"])
    before = orders_state(book)

    with pytest.raises(UndoBlockedError):
        history.undo()

    assert orders_state(book) == before


def test_lookup_undo_keeps_a_width_the_user_changed(book):
    add_columns(book)
    cell(book, "C1").column_width = 40

    message = history.undo()

    assert cell(book, "C1").column_width == 40
    assert "widths you changed" in message


def test_lookup_redo_needs_the_same_source_headers(book):
    add_columns(book)
    history.undo()
    cell(book, "B1", "Products").value = "Price"

    with pytest.raises(UndoBlockedError, match="header"):
        history.redo()


def test_lookup_forward_failure_partway_drops_history(book, monkeypatch):
    write(book, "H9", 1)
    sheet = book.sheets["Orders"]

    def fail(self, value):
        raise RuntimeError("fill failed")

    monkeypatch.setattr(xw.Range, "formula2", property(xw.Range.formula2.fget, fail))

    result = add_columns(book)

    assert result["workbook_may_be_modified"] is True
    assert sheet.range("C1").value == "Product Name"  # headers were written
    assert history.undo() is None and history.lost_reason


def test_changed_source_data_does_not_block_lookup_undo(book):
    add_columns(book)
    cell(book, "B2", "Products").value = "Renamed product"

    history.undo()

    assert cell(book, "C1").value is None


def test_protected_sheet_blocks_lookup_undo(book):
    add_columns(book)
    book.sheets["Orders"].api.Protect()

    try:
        with pytest.raises(UndoBlockedError, match="protected"):
            history.undo()

        assert len(history.undo_stack) == 1
    finally:
        book.sheets["Orders"].api.Unprotect()


def test_closed_workbook_blocks_undo(new_workbook):
    book, book.wid = new_workbook({"Orders": ORDERS}, save_as="closed.xlsx")
    write(book, "E5", 1)
    book.close()

    with pytest.raises(UndoBlockedError):
        history.undo()

    assert len(history.undo_stack) == 1


def test_error_constant_overwrite_is_restored(book):
    cell(book, "E5").api.Value2 = "#N/A"

    write(book, "E5", 1)
    history.undo()

    assert capture_cell(cell(book, "E5")).kind == "error"


def test_lookup_undo_failure_partway_is_reported(book, monkeypatch):
    add_columns(book)

    def fail(*args):
        raise RuntimeError("cannot format")

    monkeypatch.setattr(actions, "_set_number_formats", fail)

    with pytest.raises(UndoFailedError, match="clear the new cells"):
        history.undo()

    assert not history.undo_stack and not history.redo_stack


# -- charts -------------------------------------------------------------------

def test_chart_undo_redo_repeatedly(book):
    assert add_chart(book)["status"] == "success"

    for _ in range(3):
        history.undo()
        assert chart_count(book) == 0
        history.redo()
        assert chart_count(book) == 1


def test_only_same_sheet_charts_ask_before_removal(book):
    add_chart(book)

    warning = history.undo_stack[-1].confirm()

    name = book.sheets["Products"].api.ChartObjects(1).Name
    assert all(part in warning for part in (name, "sheet Products", book.name))

    add_chart(book, destination="new_sheet")
    assert history.undo_stack[-1].confirm is None


def test_chart_undo_ignores_column_resizing(book):
    add_chart(book)
    cell(book, "A1", "Products").column_width = 30

    history.undo()

    assert chart_count(book) == 0


@pytest.mark.parametrize("edit", [
    lambda c: setattr(c, "Left", c.Left + 200),
    lambda c: setattr(c.Chart.ChartTitle, "Text", "Mine"),
    lambda c: setattr(c.Chart, "ChartType", 57),
    lambda c: setattr(c.Chart.SeriesCollection(1).Format.Fill.ForeColor, "RGB", 255),
], ids=["moved", "retitled", "type", "colour"])
def test_edited_chart_is_not_deleted(book, edit):
    add_chart(book)
    edit(book.sheets["Products"].api.ChartObjects(1))

    with pytest.raises(UndoBlockedError):
        history.undo()

    assert chart_count(book) == 1


def test_chart_redo_needs_the_same_source(book):
    add_chart(book)
    history.undo()
    cell(book, "B2", "Products").value = "Changed"

    with pytest.raises(UndoBlockedError):
        history.redo()

    assert chart_count(book) == 0


def sheet_names(book):
    return [s.name for s in book.sheets]


def test_new_chart_sheet_is_removed_and_recreated(book):
    add_chart(book, destination="new_sheet")

    for _ in range(3):
        history.undo()
        assert "Chart" not in sheet_names(book)
        history.redo()
        assert chart_count(book, "Chart") == 1


def chart(s):
    return s.api.ChartObjects(1).Chart


SHEET_CHANGES = {
    "cell": lambda s: setattr(s.range("K1"), "value", "x"),
    "fill": lambda s: setattr(s.range("A1").api.Interior, "Color", 255),
    "bold": lambda s: setattr(s.range("A1").api.Font, "Bold", True),
    "column-width": lambda s: setattr(s.range("B1"), "column_width", 40),
    "row-height": lambda s: setattr(s.range("A3"), "row_height", 40),
    "comment": lambda s: s.range("A1").api.AddComment("note"),
    "shape": lambda s: s.api.Shapes.AddShape(1, 400, 20, 50, 50),
    "validation": lambda s: s.range("A1").api.Validation.Add(3, 1, 1, "a,b"),
    "conditional-format": lambda s: s.range("A1:A5").api.FormatConditions.Add(1, 3, "=1"),
    "hyperlink": lambda s: s.api.Hyperlinks.Add(s.range("A1").api, "https://example.com"),
    "tab-colour": lambda s: setattr(s.api.Tab, "Color", 255),
    "orientation": lambda s: setattr(s.api.PageSetup, "Orientation", 2),
    "page-header": lambda s: setattr(s.api.PageSetup, "CenterHeader", "H"),
    "print-area": lambda s: setattr(s.api.PageSetup, "PrintArea", "$A$1:$C$3"),
    "hidden": lambda s: setattr(s.api, "Visible", 0),
    "protected": lambda s: s.api.Protect(),
    "chart-moved": lambda s: setattr(s.api.ChartObjects(1), "Left", 300),
    "chart-title": lambda s: setattr(chart(s).ChartTitle, "Text", "Mine"),
    "axis-title": lambda s: setattr(chart(s).Axes(2), "HasTitle", True),
    "data-labels": lambda s: chart(s).SeriesCollection(1).ApplyDataLabels(),
    "axis-scale": lambda s: setattr(chart(s).Axes(2), "MaximumScale", 500),
    "gap-width": lambda s: setattr(chart(s).ChartGroups(1), "GapWidth", 10),
    "plot-fill": lambda s: setattr(chart(s).PlotArea.Format.Fill.ForeColor, "RGB", 255),
    "title-font": lambda s: setattr(chart(s).ChartTitle.Font, "Size", 30),
    "workbook-name": lambda s: s.book.api.Names.Add("mine", "='Chart'!$B$2"),
    "sheet-name": lambda s: s.api.Names.Add("local", "=Products!$A$1"),
    "formula-elsewhere": lambda s: setattr(
        s.book.sheets["Orders"].range("J1"), "formula", "=Chart!A1"
    ),
    "validation-elsewhere": lambda s: s.book.sheets["Orders"].range("J2").api.Validation.Add(
        3, 1, 1, "=Chart!$A$1:$A$3"
    ),
}


@pytest.mark.parametrize("change", SHEET_CHANGES)
def test_changed_chart_sheet_is_not_deleted(book, change):
    add_chart(book, destination="new_sheet")
    SHEET_CHANGES[change](book.sheets["Chart"])

    with pytest.raises(UndoBlockedError):
        history.undo()

    assert chart_count(book, "Chart") == 1 and len(history.undo_stack) == 1


def test_using_the_workbook_does_not_block_chart_sheet_undo(book):
    add_chart(book, destination="new_sheet")
    sheet = book.sheets["Chart"]

    sheet.activate()
    sheet.range("D30").select()
    book.app.api.ActiveWindow.Zoom = 60
    book.app.api.ActiveWindow.ScrollRow = 10
    cell(book, "B2", "Products").value = "Renamed"
    cell(book, "C2", "Products").value = 9999
    cell(book, "H1").value = "see the chart"
    book.sheets["Products"].api.ChartObjects().Add(400, 200, 100, 100)
    book.app.api.CalculateFull()
    book.save()

    history.undo()

    assert "Chart" not in sheet_names(book)


def test_own_write_on_the_chart_sheet_can_be_undone_first(book):
    add_chart(book, destination="new_sheet")
    write(book, "K20", "note", sheet="Chart")
    write(book, "B3", "=1+1", sheet="Chart")

    for _ in range(3):
        history.undo()

    assert "Chart" not in sheet_names(book)

    for _ in range(3):
        history.redo()

    assert cell(book, "K20", "Chart").value == "note"


def test_renamed_chart_sheet_keeps_history(book):
    add_chart(book, destination="new_sheet")
    book.sheets["Chart"].name = "Mine"

    with pytest.raises(UndoBlockedError):
        history.undo()

    assert len(history.undo_stack) == 1


def test_uncheckable_workbook_keeps_the_sheet_and_the_entry(new_workbook):
    book, book.wid = new_workbook({"Products": PRODUCTS}, save_as="macros.xlsm")
    add_chart(book, destination="new_sheet")

    with pytest.raises(UndoBlockedError, match="xlsx"):
        history.undo()

    assert chart_count(book, "Chart") == 1 and len(history.undo_stack) == 1


def test_temporary_copy_is_removed_even_when_checking_fails(book, monkeypatch, tmp_path):
    scratch = tmp_path / "scratch"
    scratch.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(scratch))
    add_chart(book, destination="new_sheet")
    assert not list(scratch.iterdir())

    monkeypatch.setattr(sheet_fingerprint, "_read_copy", lambda *a: 1 / 0)

    with pytest.raises(UndoBlockedError, match="could not be read"):
        history.undo()

    assert not list(scratch.iterdir())


def test_redo_chart_with_missing_source_sheet_keeps_history(book):
    add_chart(book, destination="new_sheet")
    history.undo()
    book.sheets["Products"].name = "Elsewhere"

    with pytest.raises(UndoBlockedError):
        history.redo()

    assert len(history.redo_stack) == 1 and "Chart" not in sheet_names(book)


def test_redo_chart_with_a_taken_sheet_name_keeps_history(book):
    add_chart(book, destination="new_sheet")
    history.undo()
    book.sheets.add("Chart")

    with pytest.raises(UndoBlockedError):
        history.redo()

    assert len(history.redo_stack) == 1
    assert book.sheets["Chart"].api.ChartObjects().Count == 0


def test_redo_chart_with_closed_workbook_keeps_history(new_workbook):
    book, book.wid = new_workbook({"Products": PRODUCTS}, save_as="gone.xlsx")
    add_chart(book)
    history.undo()
    book.close()

    with pytest.raises(UndoBlockedError):
        history.redo()

    assert len(history.redo_stack) == 1


# -- everything together ------------------------------------------------------

def test_mixed_operations_unwind_in_order(book):
    add_columns(book)
    add_chart(book)
    write(book, "H9", 1)

    for _ in range(3):
        history.undo()

    assert chart_count(book) == 0
    assert cell(book, "C1").value is None and cell(book, "H9").value is None

    for _ in range(3):
        history.redo()

    assert chart_count(book) == 1
    assert cell(book, "D3").value == 200 and cell(book, "H9").value == 1

    history.undo()
    write(book, "H10", 2)
    assert history.redo() is None
