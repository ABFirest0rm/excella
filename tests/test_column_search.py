"""Live Excel tests: search_columns against real worksheets.

Converted from a script that needed Excella_Test_Workbook.xlsx open.
Discovery is restricted to the test Excel instance (isolated_environment).
"""

import pytest

from excella.tools.columns import search_columns


pytestmark = pytest.mark.excel


@pytest.mark.parametrize(
    "pattern, expected_status",
    [
        ("^Sales$", "single_match"),
        ("Sales", "multiple_matches"),  # "Sales" and "Sales Rep"
        ("NonexistentColumn123", "no_match"),
    ],
)
def test_search_statuses(sales_2026_book, isolated_environment, pattern, expected_status):
    _, workbook_id = sales_2026_book

    result = search_columns.invoke({
        "workbook_id": workbook_id,
        "sheet_name": "Sales_2026",
        "pattern": pattern,
    })

    assert result["status"] == expected_status, result


def test_exact_match_reports_location(sales_2026_book, isolated_environment):
    _, workbook_id = sales_2026_book

    result = search_columns.invoke({"workbook_id": workbook_id, "pattern": "^sales rep$"})

    assert result["matches"] == [{
        "workbook_id": workbook_id,
        "workbook": workbook_id.split(":", 1)[1],
        "sheet": "Sales_2026",
        "column_index": 7,
        "header": "Sales Rep",
    }]


def test_wrong_sheet_risk_is_visible(new_workbook, isolated_environment):
    """Same header on two sheets; the active sheet wins but the other shows."""

    from excel_fixtures import PRODUCT_CATALOGUE, SALES_ORDERS

    _, workbook_id = new_workbook(
        {"Sales": SALES_ORDERS, "Product Catalogue": PRODUCT_CATALOGUE},
        active_sheet="Sales",
    )

    result = search_columns.invoke({"workbook_id": workbook_id, "pattern": "^Unit Price$"})

    assert [(m["sheet"], m["column_index"]) for m in result["matches"]] == [("Sales", 5)]
    assert [(m["sheet"], m["column_index"]) for m in result["other_locations"]] == [
        ("Product Catalogue", 3)
    ]

    scoped = search_columns.invoke({
        "workbook_id": workbook_id,
        "sheet_name": "Product Catalogue",
        "pattern": "^Unit Price$",
    })
    assert [(m["sheet"], m["column_index"]) for m in scoped["matches"]] == [("Product Catalogue", 3)]
    assert scoped["other_locations"] == []
