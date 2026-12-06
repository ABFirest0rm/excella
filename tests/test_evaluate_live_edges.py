import xlwings as xw

from excella.excel.evaluation import evaluate_formula


app = xw.apps.active
book = app.books["Excella_Lookup_Sales.xlsx"]
sheet = book.sheets["Product Catalogue"]


# 1. Scalar blank cells

for formula in (
    "=C7",
    '=XLOOKUP("P106",A2:A8,C2:C8)',
):
    result = evaluate_formula(sheet, formula)

    assert result["status"] == "success", result
    assert result["data_type"] == "blank", result
    assert result["value"] is None, result

print("PASS: Scalar blank cells")


# 2. Arrays containing blank cells

for formula in (
    "=B7:D7",
    '=XLOOKUP("P106",A2:A8,B2:D8)',
):
    result = evaluate_formula(sheet, formula)

    assert result["status"] == "success", result
    assert result["data_type"] == "array", result
    assert result["rows"] == 1, result
    assert result["columns"] == 3, result
    assert result["has_errors"] is False, result
    assert result["value"] == [
        ["Webcam", None, "Accessories"]
    ], result
    assert "cell_errors" not in result, result

print("PASS: Arrays containing blank cells")


# Temporary workbook for actual Excel errors

temp_book = app.books.add()

try:
    temp_sheet = temp_book.sheets[0]

    temp_sheet.range("A1:D4").value = [
        ["Product ID", "Product Name", "Unit Price", "Category"],
        ["P101", "Laptop", 28000, "Computers"],
        ["P102", "Mouse", None, "Accessories"],
        ["P103", "Keyboard", None, "Accessories"],
    ]

    temp_sheet.range("C3").formula = "=1/0"
    temp_sheet.range("C4").formula = "=NA()"


    # 3. Scalar errors

    scalar_cases = [
        ("=C3", "#DIV/0!", 2007),
        ('=XLOOKUP("P102",A2:A4,C2:C4)', "#DIV/0!", 2007),
        ('=XLOOKUP("P103",A2:A4,C2:C4)', "#N/A", 2042),
    ]

    for formula, error_label, error_code in scalar_cases:
        result = evaluate_formula(temp_sheet, formula)

        assert result["status"] == "error", result
        assert result["reason"] == "excel_error", result
        assert result["excel_error"] == error_label, result
        assert result["error_code"] == error_code, result

    print("PASS: Scalar Excel errors")


    # 4. Arrays containing one error

    for formula in (
        "=B3:D3",
        '=XLOOKUP("P102",A2:A4,B2:D4)',
    ):
        result = evaluate_formula(temp_sheet, formula)

        assert result["status"] == "success", result
        assert result["data_type"] == "array", result
        assert result["has_errors"] is True, result
        assert result["rows"] == 1, result
        assert result["columns"] == 3, result

        assert result["value"][0][0] == "Mouse", result
        assert result["value"][0][2] == "Accessories", result

        error_cell = result["value"][0][1]

        assert error_cell["type"] == "error", result
        assert error_cell["excel_error"] == "#DIV/0!", result

        assert len(result["cell_errors"]) == 1, result

        error = result["cell_errors"][0]

        assert error["row_offset"] == 0, result
        assert error["column_offset"] == 1, result
        assert error["excel_error"] == "#DIV/0!", result

    print("PASS: Arrays containing one error")


    # 5. Arrays containing multiple errors

    result = evaluate_formula(temp_sheet, "=B2:D4")

    assert result["status"] == "success", result
    assert result["data_type"] == "array", result
    assert result["has_errors"] is True, result
    assert result["rows"] == 3, result
    assert result["columns"] == 3, result

    assert len(result["cell_errors"]) == 2, result

    actual_errors = [
        (
            error["row_offset"],
            error["column_offset"],
            error["excel_error"],
        )
        for error in result["cell_errors"]
    ]

    assert actual_errors == [
        (1, 1, "#DIV/0!"),
        (2, 1, "#N/A"),
    ], result

    assert result["value"][0] == [
        "Laptop", 28000.0, "Computers"
    ], result

    assert result["value"][1][1]["excel_error"] == "#DIV/0!", result
    assert result["value"][2][1]["excel_error"] == "#N/A", result

    print("PASS: Arrays containing multiple errors")

finally:
    temp_book.close()


print("\nAll live evaluator edge tests passed.")
