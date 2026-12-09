"""Tests: execute_calculation (offline validation + live Excel results).

Converted from a script that needed Excella_Test_Workbook.xlsx open. All
original validation cases are kept; COUNTA cases are added.
"""

import pytest

import excella.tools.calculations as calculations
from excella.tools.aggregations import plan_column_aggregation
from excella.tools.calculations import execute_calculation
from fakes import FakeApp, FakeBook, FakeSheet, FakeXlwings


def invoke(workbook_id, formula, header="Sales"):
    return execute_calculation.invoke({
        "workbook_id": workbook_id,
        "sheet_name": "Sales_2026",
        "formula": formula,
        "expected_header": header,
    })


# -- offline: validation happens before Excel is touched ---------------------------

@pytest.mark.parametrize(
    "name, formula, reason",
    [
        ("Multiple columns", "=SUM(E2:F13)", "invalid_range"),
        ("Invalid range", "=SUM(E13:E2)", "invalid_range"),
        ("Header included", "=SUM(E1:E13)", "invalid_range"),
        ("Unsupported function", "=SQRT(E2:E13)", "unsupported_operation"),
        ("Invalid syntax", "=2+*3", "unsupported_formula"),
        ("Arbitrary formula", "=WEBSERVICE(A1)", "unsupported_formula"),
    ],
)
def test_invalid_formulas_rejected(name, formula, reason):
    result = invoke("1:Never.xlsx", formula)

    assert result == {"status": "error", "reason": reason}, name


def test_counta_passes_validation_and_is_evaluated(monkeypatch):
    sheet = FakeSheet("Sales_2026", [["Order ID", "Date", "Product"]])
    monkeypatch.setattr(
        calculations, "xw", FakeXlwings([FakeApp(1, [FakeBook("B.xlsx", [sheet])])])
    )
    seen = []
    monkeypatch.setattr(
        calculations,
        "evaluate_formula",
        lambda sheet, formula, allow_arrays: seen.append(formula)
        or {"status": "success", "value": 12.0, "data_type": "number"},
    )

    result = invoke("1:B.xlsx", "=counta(c2:c13)", header="Product")

    assert result["status"] == "success"
    assert result["value"] == 12.0
    assert seen == ["=COUNTA(C2:C13)"]


# -- live Excel ---------------------------------------------------------------------

@pytest.mark.excel
def test_plan_then_execute(sales_2026_book):
    _, workbook_id = sales_2026_book

    plan = plan_column_aggregation.invoke({
        "workbook_id": workbook_id,
        "sheet_name": "Sales_2026",
        "column_index": 5,
        "operation": "SUM",
        "expected_header": "Sales",
    })
    assert plan["status"] == "ready", plan

    result = execute_calculation.invoke({
        "workbook_id": plan["workbook_id"],
        "sheet_name": plan["sheet"],
        "formula": plan["proposed_formula"],
        "expected_header": plan["header"],
    })

    assert result["status"] == "success", result
    assert result["value"] == 138000.0
    assert result["range"] == "E2:E13"


@pytest.mark.excel
@pytest.mark.parametrize(
    "formula, header, expected",
    [
        ("=AVERAGE(E2:E13)", "Sales", 11500.0),
        ("=MIN(E2:E13)", "Sales", 900.0),
        ("=MAX(E2:E13)", "Sales", 56000.0),
        ("=COUNT(E2:E13)", "Sales", 12.0),
        ("=COUNT(C2:C13)", "Product", 0.0),  # text: no numeric cells
        ("=COUNTA(C2:C13)", "Product", 12.0),  # text: 12 non-empty cells
        ("=COUNTA(H2:H13)", "Notes", 0.0),  # empty column
    ],
)
def test_supported_operations(sales_2026_book, formula, header, expected):
    _, workbook_id = sales_2026_book

    result = invoke(workbook_id, formula, header)

    assert result["status"] == "success", result
    assert result["value"] == expected


@pytest.mark.excel
def test_wrong_header(sales_2026_book):
    _, workbook_id = sales_2026_book

    result = invoke(workbook_id, "=SUM(E2:E13)", "Profit")

    assert result["status"] == "header_mismatch", result


@pytest.mark.excel
def test_excel_error_reported(sales_2026_book):
    book, workbook_id = sales_2026_book
    book.sheets["Sales_2026"].range("E5").formula = "=1/0"

    result = invoke(workbook_id, "=SUM(E2:E13)")

    assert result["status"] == "error"
    assert result["excel_error"] == "#DIV/0!"


@pytest.mark.excel
def test_missing_sheet_reports_failure(sales_2026_book):
    _, workbook_id = sales_2026_book

    result = execute_calculation.invoke({
        "workbook_id": workbook_id,
        "sheet_name": "Nope",
        "formula": "=SUM(E2:E13)",
        "expected_header": "Sales",
    })

    assert result["status"] == "error"
    assert result["reason"] == "execution_failed"
