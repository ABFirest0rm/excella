import xlwings as xw

from excella.excel.errors import (
    is_excel_error,
    decode_excel_error,
    EXCEL_ERROR_LABELS,
)


MAX_ARRAY_CELLS = 10_000


def _handle_scalar(result: object) -> dict:
    """Normalize an individual Excel value."""

    if is_excel_error(result):
        error = decode_excel_error(result)

        return {
            "status": "error",
            "reason": "excel_error",
            "excel_error": (
                EXCEL_ERROR_LABELS[error]
                if error is not None
                else "Unknown Excel error"
            ),
            "error_code": result & 0xFFFF,
            "com_error_code": result,
        }

    if result is None:
        data_type = "blank"

    elif isinstance(result, bool):
        data_type = "boolean"

    elif isinstance(result, (int, float)):
        data_type = "number"

    elif isinstance(result, str):
        data_type = "text"

    else:
        return {
            "status": "error",
            "reason": "unsupported_result_type",
            "result_type": type(result).__name__,
        }

    return {
        "status": "success",
        "value": result,
        "data_type": data_type,
    }


def _handle_array(result: tuple | list) -> dict:
    """Normalize an Excel array while preserving its shape."""

    if not result:
        return {
            "status": "error",
            "reason": "empty_array",
        }

    if all(isinstance(row, (tuple, list)) for row in result):
        matrix = result

    elif all(
        not isinstance(item, (tuple, list))
        for item in result
    ):
        matrix = [result]

    else:
        return {
            "status": "error",
            "reason": "invalid_array_shape",
        }

    rows = len(matrix)
    columns = len(matrix[0])

    if columns == 0 or any(
        len(row) != columns for row in matrix
    ):
        return {
            "status": "error",
            "reason": "invalid_array_shape",
        }

    if rows * columns > MAX_ARRAY_CELLS:
        return {
            "status": "error",
            "reason": "result_too_large",
            "rows": rows,
            "columns": columns,
        }

    values = []
    errors = []

    for row_index, row in enumerate(matrix):
        normalized_row = []

        for column_index, cell in enumerate(row):
            normalized = _handle_scalar(cell)

            if normalized["status"] == "success":
                normalized_row.append(normalized["value"])

            else:
                error_value = {
                    "type": "error",
                    **normalized,
                }

                normalized_row.append(error_value)

                errors.append({
                    "row_offset": row_index,
                    "column_offset": column_index,
                    **normalized,
                })

        values.append(normalized_row)

    response = {
        "status": "success",
        "data_type": "array",
        "rows": rows,
        "columns": columns,
        "has_errors": bool(errors),
        "value": values,
    }

    if errors:
        response["cell_errors"] = errors

    return response


def evaluate_formula(
    sheet: xw.Sheet,
    formula: str,
    *,
    allow_arrays: bool = True,
) -> dict:
    """Evaluate a trusted Excel formula and normalize its result."""

    try:
        result = sheet.api.Evaluate(formula)

        # Extract values from an Excel Range object.
        if hasattr(result, "Rows") and hasattr(result, "Columns"):
            if result.Areas.Count != 1:
                return {
                    "status": "error",
                    "reason": "non_contiguous_result",
                }

            rows = result.Rows.Count
            columns = result.Columns.Count

            if not allow_arrays and (rows != 1 or columns != 1):
                return {
                    "status": "error",
                    "reason": "non_scalar_result",
                    "rows": rows,
                    "columns": columns,
                }

            if rows * columns > MAX_ARRAY_CELLS:
                return {
                    "status": "error",
                    "reason": "result_too_large",
                    "rows": rows,
                    "columns": columns,
                }

            result = result.Value2

        # Dispatch according to the actual result type.
        if isinstance(result, (tuple, list)):
            if not allow_arrays:
                return {
                    "status": "error",
                    "reason": "non_scalar_result",
                }

            return _handle_array(result)

        return _handle_scalar(result)

    except Exception as e:
        return {
            "status": "error",
            "reason": "evaluation_failed",
            "message": str(e),
        }
