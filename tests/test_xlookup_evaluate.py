"""Live Excel tests: XLOOKUP formulas built by our helpers, evaluated by Excel.

Converted from a print-only script; its listed expected values are asserted.
"""

import pytest

from excella.excel.evaluation import evaluate_formula
from excella.excel.formulas import build_xlookup_formula
from excella.excel.references import format_cell_reference, format_range_reference


pytestmark = pytest.mark.excel


CATALOGUE_LOOKUP = format_range_reference(2, 1, 8, 1, sheet_name="Product Catalogue")
CATALOGUE_PRICE = format_range_reference(2, 3, 8, 3, sheet_name="Product Catalogue")


@pytest.mark.parametrize(
    "name, formula, expected",
    [
        ("numeric return", build_xlookup_formula("P101", "A2:A8", "C2:C8"), 28000.0),
        ("text return", build_xlookup_formula("P102", "A2:A8", "B2:B8"), "Mouse"),
        (
            "custom fallback",
            build_xlookup_formula("P999", "A2:A8", "B2:B8", if_not_found="Not Found"),
            "Not Found",
        ),
        (
            "reverse search",
            build_xlookup_formula("P102", "A2:A8", "B2:B8", search_mode=-1),
            "Mouse revised",
        ),
    ],
)
def test_same_sheet_lookups(lookup_workbooks, name, formula, expected):
    sheet = lookup_workbooks["sales"].sheets["Product Catalogue"]
    result = evaluate_formula(sheet, formula)

    assert result["status"] == "success", (name, result)
    assert result["value"] == expected, (name, result)


def test_missing_key_returns_na(lookup_workbooks):
    sheet = lookup_workbooks["sales"].sheets["Product Catalogue"]
    result = evaluate_formula(sheet, build_xlookup_formula("P999", "A2:A8", "B2:B8"))

    assert result["status"] == "error"
    assert result["excel_error"] == "#N/A"


def test_cross_sheet_lookup(lookup_workbooks):
    sheet = lookup_workbooks["sales"].sheets["Sales"]
    formula = build_xlookup_formula("P101", CATALOGUE_LOOKUP, CATALOGUE_PRICE)

    assert evaluate_formula(sheet, formula)["value"] == 28000.0


def test_cell_reference_lookup(lookup_workbooks):
    sheet = lookup_workbooks["sales"].sheets["Sales"]  # B2 holds "P101"
    formula = build_xlookup_formula(
        format_cell_reference(2, 2),
        CATALOGUE_LOOKUP,
        CATALOGUE_PRICE,
        lookup_value_is_reference=True,
    )

    assert evaluate_formula(sheet, formula)["value"] == 28000.0


def test_cross_workbook_lookup(lookup_workbooks):
    sheet = lookup_workbooks["sales"].sheets["Sales"]
    hr_name = lookup_workbooks["hr"].name
    hr_lookup = format_range_reference(
        2, 2, 7, 2, sheet_name="Employee's Master", workbook_name=hr_name
    )
    hr_return = format_range_reference(
        2, 1, 7, 1, sheet_name="Employee's Master", workbook_name=hr_name
    )

    result = evaluate_formula(sheet, build_xlookup_formula(201, hr_lookup, hr_return))

    assert result["value"] == "Anita Rao"
