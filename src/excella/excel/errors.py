from enum import IntEnum


class ExcelError(IntEnum):
    """Excel XlCVError constants documented by Microsoft."""

    NULL = 2000
    DIV0 = 2007
    VALUE = 2015
    REF = 2023
    NAME = 2029
    NUM = 2036
    NA = 2042
    SPILL = 2045


EXCEL_ERROR_LABELS = {
    ExcelError.NULL: "#NULL!",
    ExcelError.DIV0: "#DIV/0!",
    ExcelError.VALUE: "#VALUE!",
    ExcelError.REF: "#REF!",
    ExcelError.NAME: "#NAME?",
    ExcelError.NUM: "#NUM!",
    ExcelError.NA: "#N/A",
    ExcelError.SPILL: "#SPILL!",
}

def is_excel_error(result: object) -> bool:
    """Check whether a result has Excel's COM error encoding."""

    if type(result) is not int:
        return False

    if not -(2**31) <= result < 2**31:
        return False

    unsigned = result & 0xFFFFFFFF

    return (unsigned & 0xFFFF0000) == 0x800A0000


def decode_excel_error(result: object) -> ExcelError | None:
    """Identify a known Excel error from its COM representation."""

    if not is_excel_error(result):
        return None

    error_code = result & 0xFFFF

    try:
        return ExcelError(error_code)

    except ValueError:
        return None