"""Live Excel tests: blanks and real Excel errors through evaluate_formula."""

import pytest

from excella.excel.evaluation import evaluate_formula


pytestmark = pytest.mark.excel


@pytest.fixture
def catalogue(lookup_workbooks):
    return lookup_workbooks["sales"].sheets["Product Catalogue"]


@pytest.fixture
def error_sheet(new_workbook):
    book, _ = new_workbook({"Data": [
        ["Product ID", "Product Name", "Unit Price", "Category"],
        ["P101", "Laptop", 28000, "Computers"],
        ["P102", "Mouse", None, "Accessories"],
        ["P103", "Keyboard", None, "Accessories"],
    ]})
    sheet = book.sheets["Data"]
    sheet.range("C3").formula = "=1/0"
    sheet.range("C4").formula = "=NA()"
    return sheet


@pytest.mark.parametrize("formula", ["=C7", '=XLOOKUP("P106",A2:A8,C2:C8)'])
def test_scalar_blank_cells(catalogue, formula):
    result = evaluate_formula(catalogue, formula)

    assert result["status"] == "success", result
    assert result["data_type"] == "blank", result
    assert result["value"] is None, result


@pytest.mark.parametrize("formula", ["=B7:D7", '=XLOOKUP("P106",A2:A8,B2:D8)'])
def test_arrays_containing_blank_cells(catalogue, formula):
    result = evaluate_formula(catalogue, formula)

    assert result["status"] == "success", result
    assert result["data_type"] == "array", result
    assert (result["rows"], result["columns"]) == (1, 3), result
    assert result["has_errors"] is False, result
    assert result["value"] == [["Webcam", None, "Accessories"]], result
    assert "cell_errors" not in result, result


@pytest.mark.parametrize(
    "formula, label, code",
    [
        ("=C3", "#DIV/0!", 2007),
        ('=XLOOKUP("P102",A2:A4,C2:C4)', "#DIV/0!", 2007),
        ('=XLOOKUP("P103",A2:A4,C2:C4)', "#N/A", 2042),
    ],
)
def test_scalar_excel_errors(error_sheet, formula, label, code):
    result = evaluate_formula(error_sheet, formula)

    assert result["status"] == "error", result
    assert result["reason"] == "excel_error", result
    assert result["excel_error"] == label, result
    assert result["error_code"] == code, result


@pytest.mark.parametrize("formula", ["=B3:D3", '=XLOOKUP("P102",A2:A4,B2:D4)'])
def test_arrays_containing_one_error(error_sheet, formula):
    result = evaluate_formula(error_sheet, formula)

    assert result["status"] == "success", result
    assert result["data_type"] == "array", result
    assert result["has_errors"] is True, result
    assert (result["rows"], result["columns"]) == (1, 3), result
    assert result["value"][0][0] == "Mouse", result
    assert result["value"][0][2] == "Accessories", result

    error_cell = result["value"][0][1]
    assert error_cell["type"] == "error", result
    assert error_cell["excel_error"] == "#DIV/0!", result

    assert len(result["cell_errors"]) == 1, result
    error = result["cell_errors"][0]
    assert (error["row_offset"], error["column_offset"]) == (0, 1), result
    assert error["excel_error"] == "#DIV/0!", result


def test_arrays_containing_multiple_errors(error_sheet):
    result = evaluate_formula(error_sheet, "=B2:D4")

    assert result["status"] == "success", result
    assert result["data_type"] == "array", result
    assert result["has_errors"] is True, result
    assert (result["rows"], result["columns"]) == (3, 3), result

    actual_errors = [
        (e["row_offset"], e["column_offset"], e["excel_error"])
        for e in result["cell_errors"]
    ]
    assert actual_errors == [(1, 1, "#DIV/0!"), (2, 1, "#N/A")], result

    assert result["value"][0] == ["Laptop", 28000.0, "Computers"], result
    assert result["value"][1][1]["excel_error"] == "#DIV/0!", result
    assert result["value"][2][1]["excel_error"] == "#N/A", result
