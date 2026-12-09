"""Unit tests: Excel cell/range reference construction and qualification."""

import pytest

from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)


def test_cell_references():
    assert format_cell_reference(2, 1) == "A2"
    assert format_cell_reference(2, 1, absolute_row=True) == "A$2"
    assert format_cell_reference(2, 1, absolute_column=True) == "$A2"
    assert format_cell_reference(
        2, 1, absolute_row=True, absolute_column=True
    ) == "$A$2"


def test_range_shapes():
    assert format_range_reference(2, 1, 100, 1) == "A2:A100"  # vertical
    assert format_range_reference(2, 1, 2, 5) == "A2:E2"  # horizontal
    assert format_range_reference(2, 1, 100, 5) == "A2:E100"  # rectangular


def test_independent_absolute_references():
    assert format_range_reference(
        2, 1, 100, 5,
        start_absolute_row=True,
        start_absolute_column=True,
    ) == "$A$2:E100"

    assert format_range_reference(
        2, 1, 100, 5,
        start_absolute_column=True,
        end_absolute_row=True,
    ) == "$A2:E$100"

    assert format_range_reference(
        2, 1, 100, 5,
        start_absolute_row=True,
        start_absolute_column=True,
        end_absolute_row=True,
        end_absolute_column=True,
    ) == "$A$2:$E$100"


def test_sheet_and_workbook_qualification():
    assert format_cell_reference(2, 1, sheet_name="Sales") == "'Sales'!A2"

    assert format_range_reference(
        2, 1, 100, 5, sheet_name="Product Catalogue"
    ) == "'Product Catalogue'!A2:E100"

    assert format_range_reference(
        2, 1, 100, 5, sheet_name="Employee's Master"
    ) == "'Employee''s Master'!A2:E100"

    assert format_range_reference(
        2, 1, 100, 5, sheet_name="Products", workbook_name="Inventory.xlsx"
    ) == "'[Inventory.xlsx]Products'!A2:E100"

    assert format_cell_reference(
        2, 1, sheet_name="Products", workbook_name="John's Inventory.xlsx"
    ) == "'[John''s Inventory.xlsx]Products'!A2"


def test_excel_boundaries():
    assert format_cell_reference(1, 1) == "A1"
    assert format_cell_reference(2, 27) == "AA2"
    assert format_cell_reference(1048576, 16384) == "XFD1048576"


@pytest.mark.parametrize(
    "build",
    [
        lambda: format_cell_reference(0, 1),
        lambda: format_cell_reference(1, 0),
        lambda: format_cell_reference(1048577, 1),
        lambda: format_cell_reference(1, 16385),
        lambda: format_range_reference(100, 1, 2, 5),
        lambda: format_range_reference(2, 5, 100, 1),
        lambda: format_cell_reference(2, 1, workbook_name="Inventory.xlsx"),
    ],
)
def test_invalid_references_rejected(build):
    with pytest.raises(ValueError):
        build()
