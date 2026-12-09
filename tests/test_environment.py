"""Live Excel tests: environment discovery (converted from a print-only script)."""

import pytest

from excella.excel.environment import get_excel_environment


pytestmark = pytest.mark.excel


def test_environment_lists_test_workbook(new_workbook, excel_app):
    book, workbook_id = new_workbook(
        {"Orders": [["Order ID"]], "Products": [["Product ID"]]},
        active_sheet="Products",
    )

    environment = get_excel_environment()
    info = next(wb for wb in environment.workbooks if wb.id == workbook_id)

    assert workbook_id == f"{excel_app.pid}:{book.name}"
    assert info.name == book.name
    assert [sheet.name for sheet in info.sheets] == ["Orders", "Products"]
    assert info.active_sheet == "Products"
    assert info.path is None  # unsaved workbook


def test_saved_workbook_has_path(new_workbook):
    book, workbook_id = new_workbook({"Data": [["A"]]}, save_as="Saved Book.xlsx")

    info = next(wb for wb in get_excel_environment().workbooks if wb.id == workbook_id)

    assert info.name == "Saved Book.xlsx"
    assert info.path is not None and info.path.endswith("Saved Book.xlsx")


def test_active_workbook_id_refers_to_a_listed_workbook(excel_app):
    # Reads workbook metadata only (names, sheets, paths); modifies nothing.
    environment = get_excel_environment()

    if environment.active_workbook_id is not None:
        assert environment.active_workbook_id in {wb.id for wb in environment.workbooks}
