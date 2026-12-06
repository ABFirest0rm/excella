from excella.excel.formulas import build_xlookup_formula
from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)


# ==========================================
# Literal lookup values
# ==========================================

assert build_xlookup_formula(
    1002, "A2:A100", "E2:E100"
) == "=XLOOKUP(1002,A2:A100,E2:E100,,0,1)"

assert build_xlookup_formula(
    "P102", "A2:A100", "E2:E100"
) == '=XLOOKUP("P102",A2:A100,E2:E100,,0,1)'

print("PASS: Literal lookup values")


# ==========================================
# Cell reference lookup values
# ==========================================

assert build_xlookup_formula(
    "B2",
    "$A$2:$A$100",
    "$E$2:$E$100",
    lookup_value_is_reference=True,
) == "=XLOOKUP(B2,$A$2:$A$100,$E$2:$E$100,,0,1)"

# Same input, but interpreted as literal text
assert build_xlookup_formula(
    "B2", "A2:A100", "E2:E100"
) == '=XLOOKUP("B2",A2:A100,E2:E100,,0,1)'

print("PASS: Cell reference lookup values")


# ==========================================
# Missing-value fallback
# ==========================================

assert build_xlookup_formula(
    "P999",
    "A2:A100",
    "E2:E100",
    if_not_found="Not Found",
) == '=XLOOKUP("P999",A2:A100,E2:E100,"Not Found",0,1)'

assert build_xlookup_formula(
    "P999",
    "A2:A100",
    "E2:E100",
    if_not_found=0,
) == '=XLOOKUP("P999",A2:A100,E2:E100,0,0,1)'

assert build_xlookup_formula(
    "P999",
    "A2:A100",
    "E2:E100",
    if_not_found="",
) == '=XLOOKUP("P999",A2:A100,E2:E100,"",0,1)'

print("PASS: Missing-value fallback")


# ==========================================
# Match and search modes
# ==========================================

assert build_xlookup_formula(
    "P102",
    "A2:A100",
    "E2:E100",
    search_mode=-1,
) == '=XLOOKUP("P102",A2:A100,E2:E100,,0,-1)'

assert build_xlookup_formula(
    "Mouse*",
    "A2:A100",
    "E2:E100",
    match_mode=2,
) == '=XLOOKUP("Mouse*",A2:A100,E2:E100,,2,1)'

print("PASS: Match and search modes")


# ==========================================
# Integration with reference utilities
# ==========================================

lookup_value = format_cell_reference(2, 2)

lookup_array = format_range_reference(
    2, 1, 100, 1,
    start_absolute_row=True,
    start_absolute_column=True,
    end_absolute_row=True,
    end_absolute_column=True,
    sheet_name="Products",
    workbook_name="Inventory.xlsx",
)

return_array = format_range_reference(
    2, 3, 100, 3,
    start_absolute_row=True,
    start_absolute_column=True,
    end_absolute_row=True,
    end_absolute_column=True,
    sheet_name="Products",
    workbook_name="Inventory.xlsx",
)

formula = build_xlookup_formula(
    lookup_value,
    lookup_array,
    return_array,
    lookup_value_is_reference=True,
)

assert formula == (
    "=XLOOKUP(B2,"
    "'[Inventory.xlsx]Products'!$A$2:$A$100,"
    "'[Inventory.xlsx]Products'!$C$2:$C$100,,0,1)"
)

print("PASS: Cross-workbook reference integration")


# ==========================================
# Horizontal and multi-column lookups
# ==========================================

assert build_xlookup_formula(
    "March", "B1:M1", "B5:M5"
) == '=XLOOKUP("March",B1:M1,B5:M5,,0,1)'

assert build_xlookup_formula(
    1002, "A2:A100", "B2:E100"
) == "=XLOOKUP(1002,A2:A100,B2:E100,,0,1)"

print("PASS: Horizontal and multi-column formulas")


# ==========================================
# Invalid arguments
# ==========================================

invalid_cases = [
    lambda: build_xlookup_formula(
        1002, "A2:A100", "E2:E100", match_mode=99
    ),
    lambda: build_xlookup_formula(
        1002, "A2:A100", "E2:E100", search_mode=0
    ),
    lambda: build_xlookup_formula(
        1002, "", "E2:E100"
    ),
    lambda: build_xlookup_formula(
        1002, "A2:A100", ""
    ),
    lambda: build_xlookup_formula(
        1002, "A2:A100", "E2:E100",
        lookup_value_is_reference=True,
    ),
]

for test in invalid_cases:
    try:
        test()
    except ValueError:
        pass
    else:
        raise AssertionError("Accepted invalid arguments.")

print("PASS: Invalid arguments")

print("\nAll XLOOKUP formula tests passed.")
