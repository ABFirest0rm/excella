"""Cell capture and restore against real Excel, in temporary workbooks."""

import pytest

from excella.excel.cell_snapshot import capture_cell, restore_cell

pytestmark = pytest.mark.excel


@pytest.fixture
def sheet(new_workbook):
    book, _ = new_workbook({"Data": []})
    return book.sheets["Data"]


def overwrite(cell):
    cell.api.NumberFormat = "General"
    cell.api.Formula2 = "overwritten"


def round_trip(cell, kind):
    before = capture_cell(cell)
    assert before.kind == kind

    overwrite(cell)
    note = restore_cell(cell, before)

    assert capture_cell(cell) == before
    return note


@pytest.mark.parametrize(("attribute", "content", "number_format", "kind"), [
    ("Value2", "'00123", "General", "text"),
    ("Value2", "007", "@", "text"),
    ("Value2", "'=not a formula", "General", "text"),
    ("Value2", "'", "General", "text"),
    ("Value2", 46024, "yyyy-mm-dd", "number"),
    ("Value2", 0.125, "0.0%", "number"),
    ("Value2", True, "General", "boolean"),
    ("Formula2", "=1+2", "0.00", "formula"),
    (None, None, "0.00", "blank"),
    *[("Value2", label, "General", "error") for label in (
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")],
])
def test_round_trip(sheet, attribute, content, number_format, kind):
    cell = sheet.range("B2")
    cell.api.NumberFormat = number_format

    if attribute:
        setattr(cell.api, attribute, content)

    assert round_trip(cell, kind) is None


@pytest.mark.parametrize("content", ["top", None], ids=["value", "blank"])
def test_merged_cell(sheet, content):
    sheet.range("C1").value = content
    sheet.range("C1:D1").api.Merge()

    round_trip(sheet.range("C1"), "text" if content else "blank")

    assert sheet.range("C1").api.MergeArea.Address == "$C$1:$D$1"


def test_single_cell_array(sheet):
    cell = sheet.range("E1")
    cell.api.FormulaArray = "=SUM(1,2)"

    round_trip(cell, "array")

    assert cell.api.HasArray is True


def test_long_array_is_restored_from_xml(sheet):
    cell = sheet.range("F2")
    cell.api.FormulaArray = "=SUM(1,2)"
    xml = cell.api.GetValue(11)
    cell.api.SetValue(11, xml.replace("SUM(1,2)", "SUM(" + ",".join(["R1C1"] * 70) + ")"))
    width = cell.column_width
    assert len(cell.api.Formula2) > 255

    round_trip(cell, "array")

    assert cell.api.HasArray is True
    assert cell.column_width == width


def test_member_of_multi_cell_array_is_only_compared(sheet):
    sheet.range("G1:G2").api.FormulaArray = "=ROW(A1:A2)"
    before = capture_cell(sheet.range("G1"))

    sheet.range("G1").value = 50  # Excel ignores this without an error

    assert before.kind == "array"
    assert capture_cell(sheet.range("G1")) == before


def test_spill_parent_respills(sheet):
    sheet.range("C1").api.Formula2 = "=SEQUENCE(3)"

    assert round_trip(sheet.range("C1"), "formula") is None
    assert sheet.range("C3").value == 3


def test_spill_parent_reports_an_occupied_spill_range(sheet):
    cell = sheet.range("C1")
    cell.api.Formula2 = "=SEQUENCE(3)"
    before = capture_cell(cell)
    overwrite(cell)
    sheet.range("C2").value = "mine"

    note = restore_cell(cell, before)

    assert "#SPILL!" in note
    assert sheet.range("C2").value == "mine"


def test_spill_child_lets_the_parent_fill_again(sheet):
    sheet.range("C1").api.Formula2 = "=SEQUENCE(3)"

    assert round_trip(sheet.range("C2"), "spill") is None
    assert sheet.range("C2").value == 2


def test_restore_on_protected_sheet_changes_nothing(sheet):
    cell = sheet.range("B2")
    cell.value = "kept"
    before = capture_cell(cell)
    sheet.api.Protect()

    try:
        with pytest.raises(Exception):
            restore_cell(cell, before)

        assert capture_cell(cell) == before
    finally:
        sheet.api.Unprotect()
