"""Unit tests: decoding Excel's COM error encoding.

Converted from a print-only script: the printed decode table is now asserted.
"""

import pytest

from excella.excel.errors import (
    EXCEL_ERROR_LABELS,
    ExcelError,
    decode_excel_error,
    is_excel_error,
)


@pytest.mark.parametrize(
    "com_value, expected, label",
    [
        (-2146826281, ExcelError.DIV0, "#DIV/0!"),
        (-2146826252, ExcelError.NUM, "#NUM!"),
        (-2146826273, ExcelError.VALUE, "#VALUE!"),
        (-2146826259, ExcelError.NAME, "#NAME?"),
        (-2146826265, ExcelError.REF, "#REF!"),
        (-2146826246, ExcelError.NA, "#N/A"),
        (-2146826288, ExcelError.NULL, "#NULL!"),
        (-2146826243, ExcelError.SPILL, "#SPILL!"),
    ],
)
def test_known_errors_decoded(com_value, expected, label):
    assert is_excel_error(com_value)
    assert decode_excel_error(com_value) is expected
    assert EXCEL_ERROR_LABELS[expected] == label


@pytest.mark.parametrize(
    "value",
    # A float with an error's numeric value is a real number, not an error.
    [-2146826281.0, 138000.0, True, "Hello", 100, None],
    ids=repr,
)
def test_non_errors_not_decoded(value):
    assert not is_excel_error(value)
    assert decode_excel_error(value) is None


def test_unknown_error_code_detected_but_not_decoded():
    unknown_error = 0x800AFFFF - (2**32)

    assert is_excel_error(unknown_error)
    assert decode_excel_error(unknown_error) is None
