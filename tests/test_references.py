from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)


# ==========================================
# Cell references
# ==========================================

assert format_cell_reference(2, 1) == "A2"

assert format_cell_reference(
    2, 1, absolute_row=True
) == "A$2"

assert format_cell_reference(
    2, 1, absolute_column=True
) == "$A2"

assert format_cell_reference(
    2, 1,
    absolute_row=True,
    absolute_column=True,
) == "$A$2"

print("PASS: Cell references")


# ==========================================
# Range shapes
# ==========================================

# Vertical
assert format_range_reference(
    2, 1, 100, 1
) == "A2:A100"

# Horizontal
assert format_range_reference(
    2, 1, 2, 5
) == "A2:E2"

# Rectangular
assert format_range_reference(
    2, 1, 100, 5
) == "A2:E100"

print("PASS: Range shapes")


# ==========================================
# Independent absolute references
# ==========================================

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

print("PASS: Independent absolute references")


# ==========================================
# Sheet and workbook qualification
# ==========================================

assert format_cell_reference(
    2, 1,
    sheet_name="Sales",
) == "'Sales'!A2"

assert format_range_reference(
    2, 1, 100, 5,
    sheet_name="Product Catalogue",
) == "'Product Catalogue'!A2:E100"

assert format_range_reference(
    2, 1, 100, 5,
    sheet_name="Employee's Master",
) == "'Employee''s Master'!A2:E100"

assert format_range_reference(
    2, 1, 100, 5,
    sheet_name="Products",
    workbook_name="Inventory.xlsx",
) == "'[Inventory.xlsx]Products'!A2:E100"

assert format_cell_reference(
    2, 1,
    sheet_name="Products",
    workbook_name="John's Inventory.xlsx",
) == "'[John''s Inventory.xlsx]Products'!A2"

print("PASS: Sheet and workbook qualification")


# ==========================================
# Excel boundaries
# ==========================================

assert format_cell_reference(1, 1) == "A1"
assert format_cell_reference(2, 27) == "AA2"

assert format_cell_reference(
    1048576, 16384
) == "XFD1048576"

print("PASS: Excel boundaries")


# ==========================================
# Invalid references
# ==========================================

invalid_cases = [
    lambda: format_cell_reference(0, 1),
    lambda: format_cell_reference(1, 0),
    lambda: format_cell_reference(1048577, 1),
    lambda: format_cell_reference(1, 16385),
    lambda: format_range_reference(100, 1, 2, 5),
    lambda: format_range_reference(2, 5, 100, 1),
    lambda: format_cell_reference(
        2, 1,
        workbook_name="Inventory.xlsx",
    ),
]

for test in invalid_cases:
    try:
        test()
    except ValueError:
        pass
    else:
        raise AssertionError("Invalid reference accepted.")

print("PASS: Invalid references")

print("\nAll reference formatting tests passed.")