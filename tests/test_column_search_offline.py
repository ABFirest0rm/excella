"""Unit tests: search_columns priority and other_locations (no Excel).

The wrong-sheet risk: both "Sales" and "Product Catalogue" have a
"Unit Price" header. Priority (active sheet first) must be preserved, but
the lower-priority match must be visible so the agent can pick the sheet
the user named instead of silently accepting the first one.
"""

import pytest

import excella.tools.columns as columns
from excella.schemas import ExcelEnvironment, SheetInfo, WorkbookInfo
from excella.tools.columns import MAX_OTHER_LOCATIONS, search_columns
from fakes import FakeApp, FakeBook, FakeSheet, FakeXlwings


PID = 7


def workbook_info(book: FakeBook, active_sheet: str) -> WorkbookInfo:
    return WorkbookInfo(
        id=f"{PID}:{book.name}",
        name=book.name,
        sheets=[SheetInfo(name=name) for name in book.sheets],
        active_sheet=active_sheet,
    )


@pytest.fixture
def excel(monkeypatch):
    sales = FakeBook("Sales.xlsx", [
        FakeSheet("Sales", [["Order ID", "Product ID", "Unit Price"]]),
        FakeSheet("Product Catalogue", [["Product ID", "Product Name", "Unit Price"]]),
    ])
    hr = FakeBook("HR.xlsx", [
        FakeSheet("Product Catalogue", [["Product ID", "Unit Price"]]),
        FakeSheet("Staff", [["Name", "Hourly Rate"]]),
    ])

    environment = ExcelEnvironment(
        active_workbook_id=f"{PID}:Sales.xlsx",
        workbooks=[workbook_info(sales, "Sales"), workbook_info(hr, "Staff")],
    )

    monkeypatch.setattr(columns, "xw", FakeXlwings([FakeApp(PID, [sales, hr])]))
    monkeypatch.setattr(columns, "get_excel_environment", lambda: environment)
    return environment


def locations(matches):
    return [(m["workbook"], m["sheet"], m["column_index"]) for m in matches]


def test_workbook_scope_keeps_priority_and_exposes_other_sheet(excel):
    result = search_columns.invoke({"pattern": "^Unit Price$", "workbook_id": f"{PID}:Sales.xlsx"})

    # Priority preserved: the active sheet's match is still "the" match.
    assert result["status"] == "single_match"
    assert locations(result["matches"]) == [("Sales.xlsx", "Sales", 3)]
    # The same header on another sheet of the workbook is now visible.
    assert locations(result["other_locations"]) == [("Sales.xlsx", "Product Catalogue", 3)]


def test_workbook_scope_never_reports_other_workbooks(excel):
    result = search_columns.invoke({"pattern": "^Unit Price$", "workbook_id": f"{PID}:Sales.xlsx"})

    assert all(m["workbook"] == "Sales.xlsx" for m in result["other_locations"])


def test_sheet_scope_only_reports_that_sheet_name(excel):
    result = search_columns.invoke({"pattern": "^Unit Price$", "sheet_name": "Product Catalogue"})

    # Active workbook first, then the same-named sheet in other workbooks.
    assert locations(result["matches"]) == [("Sales.xlsx", "Product Catalogue", 3)]
    assert locations(result["other_locations"]) == [("HR.xlsx", "Product Catalogue", 2)]
    assert {m["sheet"] for m in result["other_locations"]} == {"Product Catalogue"}


def test_workbook_and_sheet_scope_has_no_alternatives(excel):
    result = search_columns.invoke({
        "pattern": "^Unit Price$",
        "workbook_id": f"{PID}:Sales.xlsx",
        "sheet_name": "Product Catalogue",
    })

    assert locations(result["matches"]) == [("Sales.xlsx", "Product Catalogue", 3)]
    assert result["other_locations"] == []


def test_unscoped_search_keeps_priority_and_lists_lower_levels(excel):
    result = search_columns.invoke({"pattern": "^Unit Price$"})

    assert locations(result["matches"]) == [("Sales.xlsx", "Sales", 3)]
    assert locations(result["other_locations"]) == [
        ("Sales.xlsx", "Product Catalogue", 3),
        ("HR.xlsx", "Product Catalogue", 2),
    ]


def test_unique_header_has_no_other_locations(excel):
    result = search_columns.invoke({"pattern": "^Hourly Rate$"})

    assert locations(result["matches"]) == [("HR.xlsx", "Staff", 2)]
    assert result["other_locations"] == []


def test_no_match(excel):
    result = search_columns.invoke({"pattern": "^Nonexistent$"})

    assert result["status"] == "no_match"
    assert result["matches"] == []
    assert result["other_locations"] == []


def test_multiple_matches_on_first_level(excel):
    result = search_columns.invoke({"pattern": "Product", "workbook_id": f"{PID}:Sales.xlsx"})

    assert result["status"] == "single_match"  # only Sales!Product ID on the active sheet
    assert locations(result["other_locations"]) == [
        ("Sales.xlsx", "Product Catalogue", 1),
        ("Sales.xlsx", "Product Catalogue", 2),
    ]


def test_other_locations_are_capped(monkeypatch):
    sheets = [FakeSheet(f"S{i}", [["Amount"]]) for i in range(MAX_OTHER_LOCATIONS + 5)]
    book = FakeBook("Big.xlsx", sheets)
    environment = ExcelEnvironment(
        active_workbook_id=f"{PID}:Big.xlsx",
        workbooks=[workbook_info(book, "S0")],
    )
    monkeypatch.setattr(columns, "xw", FakeXlwings([FakeApp(PID, [book])]))
    monkeypatch.setattr(columns, "get_excel_environment", lambda: environment)

    result = search_columns.invoke({"pattern": "Amount"})

    assert len(result["other_locations"]) == MAX_OTHER_LOCATIONS


@pytest.mark.parametrize(
    "args, error",
    [
        ({"pattern": "("}, "Invalid regex pattern"),
        ({"pattern": "x" * 201}, "Regex pattern is too long."),
        ({"pattern": "x", "workbook_id": f"{PID}:Missing.xlsx"}, "Workbook not found"),
    ],
)
def test_invalid_requests(excel, args, error):
    result = search_columns.invoke(args)
    assert error in result["error"]


def test_unknown_sheet_reports_available_sheets(excel):
    result = search_columns.invoke({"pattern": "x", "sheet_name": "Nope"})

    assert result["error"] == "sheet_not_found"
    assert "Product Catalogue" in result["available_sheets"]["Sales.xlsx"]
