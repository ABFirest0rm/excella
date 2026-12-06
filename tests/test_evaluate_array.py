import xlwings as xw

from excella.excel.evaluation import (
    evaluate_formula,
    _handle_scalar,
    _handle_array,
)


# Pure Python tests

assert _handle_scalar(None)["data_type"] == "blank"

result = _handle_array((
    ("Laptop", 28000.0, "Computers"),
))

assert result["status"] == "success"
assert result["rows"] == 1
assert result["columns"] == 3
assert result["value"] == [
    ["Laptop", 28000.0, "Computers"]
]

print("PASS: Array normalization")


# Error inside an array

result = _handle_array((
    ("Laptop", -2146826246, "Computers", None),
))

assert result["status"] == "success"
assert result["has_errors"] is True
assert result["rows"] == 1
assert result["columns"] == 4

assert result["value"][0][0] == "Laptop"

error_cell = result["value"][0][1]

assert error_cell["type"] == "error"
assert error_cell["reason"] == "excel_error"
assert error_cell["excel_error"] == "#N/A"
assert error_cell["error_code"] == 2042

assert result["value"][0][2] == "Computers"
assert result["value"][0][3] is None

assert result["cell_errors"][0]["row_offset"] == 0
assert result["cell_errors"][0]["column_offset"] == 1

print("PASS: Array error handling")


# Blank cells

result = _handle_array(((100, None, 300),))

assert result["value"] == [[100, None, 300]]
assert "cell_errors" not in result

print("PASS: Blank cells")


# Invalid array shape

assert _handle_array(
    ((1, 2), (3,))
)["status"] == "error"

print("PASS: Invalid array shape")


# Live Excel tests

app = xw.apps.active
book = app.books["Excella_Lookup_Sales.xlsx"]
sheet = book.sheets["Product Catalogue"]


# Single-column XLOOKUP

result = evaluate_formula(
    sheet,
    '=XLOOKUP("P101",A2:A8,C2:C8)',
)

assert result["status"] == "success"
assert result["value"] == 28000.0

print("PASS: Single-value XLOOKUP")


# Multiple-column XLOOKUP

result = evaluate_formula(
    sheet,
    '=XLOOKUP("P101",A2:A8,B2:D8)',
)

assert result["status"] == "success"
assert result["data_type"] == "array"
assert result["rows"] == 1
assert result["columns"] == 3
assert result["value"] == [
    ["Laptop", 28000.0, "Computers"]
]

print("PASS: Multiple-column XLOOKUP")


# Direct range

result = evaluate_formula(sheet, "=A2:D3")

assert result["status"] == "success"
assert result["rows"] == 2
assert result["columns"] == 4

print("PASS: Direct range evaluation")


# Backward compatibility

result = evaluate_formula(
    sheet,
    '=XLOOKUP("P101",A2:A8,B2:D8)',
    allow_arrays=False,
)

assert result["status"] == "error"
assert result["reason"] == "non_scalar_result"

print("PASS: Scalar-only restriction")


print("\nAll array evaluation tests passed.")