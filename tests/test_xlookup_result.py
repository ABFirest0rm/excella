"""Live Excel characterisation: what raw ``Worksheet.Evaluate`` returns.

Converted from an exploration script. It documents the COM behaviour that
evaluate_formula depends on: a lookup that returns a reference comes back as
a Range-like object (with Rows/Columns/Value2), while a missing key comes back
as a COM error integer.
"""

import pytest

from excella.excel.errors import ExcelError, decode_excel_error


pytestmark = pytest.mark.excel


def value_of(result):
    """Unwrap a Range-like result to its Value2, else return it directly."""
    return result.Value2 if hasattr(result, "Value2") else result


@pytest.fixture
def catalogue(lookup_workbooks):
    return lookup_workbooks["sales"].sheets["Product Catalogue"]


@pytest.mark.parametrize(
    "formula, expected",
    [
        ('=XLOOKUP("P101",A2:A8,C2:C8)', 28000.0),
        ('=XLOOKUP("P102",A2:A8,B2:B8)', "Mouse"),
        ('=XLOOKUP("P102",A2:A8,B2:B8,,0,-1)', "Mouse revised"),
    ],
)
def test_single_cell_lookups(catalogue, formula, expected):
    assert value_of(catalogue.api.Evaluate(formula)) == expected


def test_missing_key_is_com_error_integer(catalogue):
    result = catalogue.api.Evaluate('=XLOOKUP("P999",A2:A8,B2:B8)')

    assert decode_excel_error(result) is ExcelError.NA


def test_multi_column_lookup_returns_range_object(catalogue):
    result = catalogue.api.Evaluate('=XLOOKUP("P101",A2:A8,B2:D8)')

    assert hasattr(result, "Rows") and hasattr(result, "Columns")
    assert (result.Rows.Count, result.Columns.Count) == (1, 3)
    assert result.Value2 == (("Laptop", 28000.0, "Computers"),)
