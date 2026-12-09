"""Tests: evaluate_formula result normalization.

Offline tests feed known COM return values through a fake ``sheet.api``.
The live tests (marked ``excel``) characterise what real Excel returns for
the same formulas; they replace the original print-only exploration script.
"""

from types import SimpleNamespace

import pytest

from excella.excel.evaluation import evaluate_formula


def fake_sheet(returns=None, raises=None):
    def evaluate(formula):
        if raises:
            raise raises
        return returns

    return SimpleNamespace(api=SimpleNamespace(Evaluate=evaluate))


class FakeRange:
    """Mimics the COM Range object Evaluate returns for references."""

    def __init__(self, value2, rows, columns, areas=1):
        self.Value2 = value2
        self.Rows = SimpleNamespace(Count=rows)
        self.Columns = SimpleNamespace(Count=columns)
        self.Areas = SimpleNamespace(Count=areas)


# -- offline --------------------------------------------------------------------

@pytest.mark.parametrize(
    "returned, value, data_type",
    [
        (138000.0, 138000.0, "number"),
        ("Hello Excella", "Hello Excella", "text"),
        ("", "", "text"),
        (True, True, "boolean"),
        (None, None, "blank"),
    ],
    ids=repr,
)
def test_scalar_results(returned, value, data_type):
    result = evaluate_formula(fake_sheet(returned), "=X")

    assert result == {"status": "success", "value": value, "data_type": data_type}


@pytest.mark.parametrize(
    "com_value, label, code",
    [(-2146826281, "#DIV/0!", 2007), (-2146826246, "#N/A", 2042), (-2146826259, "#NAME?", 2029)],
)
def test_scalar_excel_errors(com_value, label, code):
    result = evaluate_formula(fake_sheet(com_value), "=X")

    assert result["status"] == "error"
    assert result["reason"] == "excel_error"
    assert result["excel_error"] == label
    assert result["error_code"] == code
    assert result["com_error_code"] == com_value


def test_tuple_result_is_an_array():
    result = evaluate_formula(fake_sheet((("Laptop", 28000.0, "Computers"),)), "=X")

    assert result["data_type"] == "array"
    assert result["value"] == [["Laptop", 28000.0, "Computers"]]


def test_range_object_is_unwrapped():
    single = FakeRange(28000.0, 1, 1)
    assert evaluate_formula(fake_sheet(single), "=C2")["value"] == 28000.0

    row = FakeRange((("Webcam", None, "Accessories"),), 1, 3)
    result = evaluate_formula(fake_sheet(row), "=B7:D7")
    assert result["value"] == [["Webcam", None, "Accessories"]]


def test_scalar_only_mode_rejects_arrays_and_multi_cell_ranges():
    tuple_result = evaluate_formula(fake_sheet(((1, 2),)), "=X", allow_arrays=False)
    assert tuple_result == {"status": "error", "reason": "non_scalar_result"}

    range_result = evaluate_formula(fake_sheet(FakeRange(((1,), (2,)), 2, 1)), "=X", allow_arrays=False)
    assert range_result["reason"] == "non_scalar_result"
    assert (range_result["rows"], range_result["columns"]) == (2, 1)


def test_non_contiguous_and_oversized_ranges_rejected():
    multi_area = FakeRange(None, 1, 1, areas=2)
    assert evaluate_formula(fake_sheet(multi_area), "=X")["reason"] == "non_contiguous_result"

    huge = FakeRange(None, 10_001, 1)
    assert evaluate_formula(fake_sheet(huge), "=X")["reason"] == "result_too_large"


def test_unsupported_result_type():
    result = evaluate_formula(fake_sheet(object()), "=X")
    assert result["reason"] == "unsupported_result_type"


def test_evaluation_exception_is_reported():
    result = evaluate_formula(fake_sheet(raises=RuntimeError("COM failure")), "=X")

    assert result["status"] == "error"
    assert result["reason"] == "evaluation_failed"
    assert "COM failure" in result["message"]


# -- live Excel -------------------------------------------------------------------

@pytest.mark.excel
@pytest.mark.parametrize(
    "formula, expected",
    [
        ("=SUM(E2:E13)", {"value": 138000.0, "data_type": "number"}),
        ("=AVERAGE(E2:E13)", {"value": 11500.0, "data_type": "number"}),
        ("=COUNT(E2:E13)", {"value": 12.0, "data_type": "number"}),
        ("=COUNTA(C2:C13)", {"value": 12.0, "data_type": "number"}),
        ("=TRUE()", {"value": True, "data_type": "boolean"}),
        ('="Hello Excella"', {"value": "Hello Excella", "data_type": "text"}),
        ('=""', {"value": "", "data_type": "text"}),
        ("=E2", {"value": 56000.0, "data_type": "number"}),
        # Evaluate also accepts expressions without "=".
        ("100+50", {"value": 150.0, "data_type": "number"}),
        ('"Hello"', {"value": "Hello", "data_type": "text"}),
        ("E2", {"value": 56000.0, "data_type": "number"}),
    ],
)
def test_live_scalar_results(sales_2026_book, formula, expected):
    book, _ = sales_2026_book
    result = evaluate_formula(book.sheets["Sales_2026"], formula, allow_arrays=False)

    assert result == {"status": "success", **expected}


@pytest.mark.excel
@pytest.mark.parametrize(
    "formula, label",
    [("=1/0", "#DIV/0!"), ("=NA()", "#N/A"), ("Hello", "#NAME?")],
)
def test_live_errors(sales_2026_book, formula, label):
    book, _ = sales_2026_book
    result = evaluate_formula(book.sheets["Sales_2026"], formula, allow_arrays=False)

    assert result["status"] == "error"
    assert result["excel_error"] == label


@pytest.mark.excel
@pytest.mark.parametrize("formula", ["=E2:E4", "E2:E4"])
def test_live_scalar_only_rejects_ranges(sales_2026_book, formula):
    book, _ = sales_2026_book
    result = evaluate_formula(book.sheets["Sales_2026"], formula, allow_arrays=False)

    assert result["status"] == "error"
    assert result["reason"] == "non_scalar_result"
