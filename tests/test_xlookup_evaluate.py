from pprint import pprint

import xlwings as xw

from excella.excel.evaluation import evaluate_formula
from excella.excel.formulas import build_xlookup_formula
from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)


def main():
    app = xw.apps.active

    sales_book = app.books["Excella_Lookup_Sales.xlsx"]
    sales = sales_book.sheets["Sales"]
    catalogue = sales_book.sheets["Product Catalogue"]

    cases = [
        (
            "Numeric return",
            catalogue,
            build_xlookup_formula(
                "P101", "A2:A8", "C2:C8"
            ),
            28000,
        ),
        (
            "Text return",
            catalogue,
            build_xlookup_formula(
                "P102", "A2:A8", "B2:B8"
            ),
            "Mouse",
        ),
        (
            "Missing key",
            catalogue,
            build_xlookup_formula(
                "P999", "A2:A8", "B2:B8"
            ),
            "#N/A",
        ),
        (
            "Custom fallback",
            catalogue,
            build_xlookup_formula(
                "P999", "A2:A8", "B2:B8",
                if_not_found="Not Found",
            ),
            "Not Found",
        ),
        (
            "Reverse search",
            catalogue,
            build_xlookup_formula(
                "P102", "A2:A8", "B2:B8",
                search_mode=-1,
            ),
            "Mouse revised",
        ),
    ]

    # Cross-sheet references
    lookup_array = format_range_reference(
        2, 1, 8, 1,
        sheet_name="Product Catalogue",
    )

    return_array = format_range_reference(
        2, 3, 8, 3,
        sheet_name="Product Catalogue",
    )

    cases.append((
        "Cross-sheet lookup",
        sales,
        build_xlookup_formula(
            "P101", lookup_array, return_array
        ),
        28000,
    ))

    # Lookup value from a cell
    cases.append((
        "Cell reference lookup",
        sales,
        build_xlookup_formula(
            format_cell_reference(2, 2),
            lookup_array,
            return_array,
            lookup_value_is_reference=True,
        ),
        28000,
    ))

    # Cross-workbook references
    hr_lookup = format_range_reference(
        2, 2, 7, 2,
        sheet_name="Employee's Master",
        workbook_name="Excella_Lookup_HR.xlsx",
    )

    hr_return = format_range_reference(
        2, 1, 7, 1,
        sheet_name="Employee's Master",
        workbook_name="Excella_Lookup_HR.xlsx",
    )

    cases.append((
        "Cross-workbook lookup",
        sales,
        build_xlookup_formula(
            201, hr_lookup, hr_return
        ),
        "Anita Rao",
    ))

    for name, sheet, formula, expected in cases:
        print(f"\nTEST: {name}")
        print(f"Expected: {expected}")

        result = evaluate_formula(sheet, formula)

        pprint(result)
        print("-" * 50)


if __name__ == "__main__":
    main()