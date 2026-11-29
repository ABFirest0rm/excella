import xlwings as xw

from excella.excel.errors import (
    is_excel_error,
    decode_excel_error,
    EXCEL_ERROR_LABELS,
)


def evaluate_scalar(sheet: xw.Sheet, formula: str) -> dict:
    """Evaluate a trusted Excel formula and return a scalar result."""

    try:
        result = sheet.api.Evaluate(formula)

    except Exception as e:
        return {
            "status": "error",
            "formula": formula,
            "reason": "evaluation_failed",
            "message": str(e),
        }

    if is_excel_error(result):
        error = decode_excel_error(result)

        return {
            "status": "error",
            "formula": formula,
            "reason": "excel_error",
            "excel_error": (
                EXCEL_ERROR_LABELS[error]
                if error is not None
                else "Unknown Excel error"
            ),
            "error_code": result & 0xFFFF,
            "com_error_code": result,
        }

    if isinstance(result, bool):
        data_type = "boolean"

    elif isinstance(result, (int, float)):
        data_type = "number"

    elif isinstance(result, str):
        data_type = "text"

    else:
        return {
            "status": "error",
            "formula": formula,
            "reason": "unsupported_result_type",
            "result_type": type(result).__name__,
        }

    return {
        "status": "success",
        "formula": formula,
        "value": result,
        "data_type": data_type,
    }
