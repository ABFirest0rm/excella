"""Unit tests: XLOOKUP formula construction from trusted parts."""

import pytest

from excella.excel.formulas import build_xlookup_formula
from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)


def test_literal_lookup_values():
    assert build_xlookup_formula(
        1002, "A2:A100", "E2:E100"
    ) == "=XLOOKUP(1002,A2:A100,E2:E100,,0,1)"

    assert build_xlookup_formula(
        "P102", "A2:A100", "E2:E100"
    ) == '=XLOOKUP("P102",A2:A100,E2:E100,,0,1)'


def test_cell_reference_lookup_values():
    assert build_xlookup_formula(
        "B2", "$A$2:$A$100", "$E$2:$E$100", lookup_value_is_reference=True
    ) == "=XLOOKUP(B2,$A$2:$A$100,$E$2:$E$100,,0,1)"

    # Same input, but interpreted as literal text.
    assert build_xlookup_formula(
        "B2", "A2:A100", "E2:E100"
    ) == '=XLOOKUP("B2",A2:A100,E2:E100,,0,1)'


@pytest.mark.parametrize(
    "fallback, expected",
    [
        ("Not Found", '=XLOOKUP("P999",A2:A100,E2:E100,"Not Found",0,1)'),
        (0, '=XLOOKUP("P999",A2:A100,E2:E100,0,0,1)'),
        ("", '=XLOOKUP("P999",A2:A100,E2:E100,"",0,1)'),
        (False, '=XLOOKUP("P999",A2:A100,E2:E100,FALSE,0,1)'),
    ],
)
def test_missing_value_fallback(fallback, expected):
    assert build_xlookup_formula(
        "P999", "A2:A100", "E2:E100", if_not_found=fallback
    ) == expected


def test_match_and_search_modes():
    assert build_xlookup_formula(
        "P102", "A2:A100", "E2:E100", search_mode=-1
    ) == '=XLOOKUP("P102",A2:A100,E2:E100,,0,-1)'

    assert build_xlookup_formula(
        "Mouse*", "A2:A100", "E2:E100", match_mode=2
    ) == '=XLOOKUP("Mouse*",A2:A100,E2:E100,,2,1)'


def test_cross_workbook_reference_integration():
    absolute = {
        "start_absolute_row": True,
        "start_absolute_column": True,
        "end_absolute_row": True,
        "end_absolute_column": True,
    }

    lookup_array = format_range_reference(
        2, 1, 100, 1, sheet_name="Products", workbook_name="Inventory.xlsx", **absolute
    )
    return_array = format_range_reference(
        2, 3, 100, 3, sheet_name="Products", workbook_name="Inventory.xlsx", **absolute
    )

    formula = build_xlookup_formula(
        format_cell_reference(2, 2),
        lookup_array,
        return_array,
        lookup_value_is_reference=True,
    )

    assert formula == (
        "=XLOOKUP(B2,"
        "'[Inventory.xlsx]Products'!$A$2:$A$100,"
        "'[Inventory.xlsx]Products'!$C$2:$C$100,,0,1)"
    )


def test_horizontal_and_multi_column_formulas():
    assert build_xlookup_formula(
        "March", "B1:M1", "B5:M5"
    ) == '=XLOOKUP("March",B1:M1,B5:M5,,0,1)'

    assert build_xlookup_formula(
        1002, "A2:A100", "B2:E100"
    ) == "=XLOOKUP(1002,A2:A100,B2:E100,,0,1)"


@pytest.mark.parametrize(
    "build",
    [
        lambda: build_xlookup_formula(1002, "A2:A100", "E2:E100", match_mode=99),
        lambda: build_xlookup_formula(1002, "A2:A100", "E2:E100", search_mode=0),
        lambda: build_xlookup_formula(1002, "", "E2:E100"),
        lambda: build_xlookup_formula(1002, "A2:A100", ""),
        lambda: build_xlookup_formula(
            1002, "A2:A100", "E2:E100", lookup_value_is_reference=True
        ),
    ],
)
def test_invalid_arguments_rejected(build):
    with pytest.raises(ValueError):
        build()
