"""Tests: array normalization (offline) and array evaluation (live Excel)."""

import pytest

from excella.excel.evaluation import _handle_array, _handle_scalar, evaluate_formula


# -- offline --------------------------------------------------------------------

def test_blank_scalar():
    assert _handle_scalar(None)["data_type"] == "blank"


def test_array_normalization():
    result = _handle_array((("Laptop", 28000.0, "Computers"),))

    assert result["status"] == "success"
    assert result["rows"] == 1
    assert result["columns"] == 3
    assert result["value"] == [["Laptop", 28000.0, "Computers"]]


def test_error_inside_array():
    result = _handle_array((("Laptop", -2146826246, "Computers", None),))

    assert result["status"] == "success"
    assert result["has_errors"] is True
    assert (result["rows"], result["columns"]) == (1, 4)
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


def test_blank_cells_in_array():
    result = _handle_array(((100, None, 300),))

    assert result["value"] == [[100, None, 300]]
    assert "cell_errors" not in result


def test_one_dimensional_tuple_becomes_single_row():
    assert _handle_array((1, 2, 3))["value"] == [[1, 2, 3]]


@pytest.mark.parametrize("bad", [((1, 2), (3,)), ((1,), 2), ()], ids=repr)
def test_invalid_array_shape(bad):
    assert _handle_array(bad)["status"] == "error"


# -- live Excel -------------------------------------------------------------------

@pytest.fixture
def catalogue(lookup_workbooks):
    return lookup_workbooks["sales"].sheets["Product Catalogue"]


@pytest.mark.excel
def test_live_single_value_xlookup(catalogue):
    result = evaluate_formula(catalogue, '=XLOOKUP("P101",A2:A8,C2:C8)')

    assert result["status"] == "success"
    assert result["value"] == 28000.0


@pytest.mark.excel
def test_live_multi_column_xlookup(catalogue):
    result = evaluate_formula(catalogue, '=XLOOKUP("P101",A2:A8,B2:D8)')

    assert result["status"] == "success"
    assert result["data_type"] == "array"
    assert (result["rows"], result["columns"]) == (1, 3)
    assert result["value"] == [["Laptop", 28000.0, "Computers"]]


@pytest.mark.excel
def test_live_direct_range(catalogue):
    result = evaluate_formula(catalogue, "=A2:D3")

    assert result["status"] == "success"
    assert (result["rows"], result["columns"]) == (2, 4)


@pytest.mark.excel
def test_live_scalar_only_restriction(catalogue):
    result = evaluate_formula(catalogue, '=XLOOKUP("P101",A2:A8,B2:D8)', allow_arrays=False)

    assert result["status"] == "error"
    assert result["reason"] == "non_scalar_result"
