"""Pure helpers for grouping XLOOKUP return columns and labelling results.

Nothing in this module talks to Excel, so it can be unit-tested without COM.

Why this exists:
- XLOOKUP's return_array must be one rectangular range, so noncontiguous
  return columns (e.g. B and D) need one formula per contiguous run.
  The model should not have to know that; Python splits and merges.
- A positional 2D array (``[["Webcam", None, "Accessories"]]``) forces the
  model to map positions back to headers from an earlier message. Labelled,
  typed ``fields`` state each value's header, column and data type directly.
"""

from dataclasses import dataclass
from typing import Any

from excella.excel.evaluation import _handle_scalar
from excella.tools.aggregations import column_letter


@dataclass(frozen=True)
class GroupResult:
    """Evaluation outcome for one contiguous run of return columns."""

    columns: list[int]
    formula: str
    return_array: str
    result: dict[str, Any]


def group_contiguous_columns(columns: list[int]) -> list[list[int]]:
    """Split columns into runs of consecutive ascending indices.

    Order is preserved, so results can be reported in the order requested.

    [2, 3, 4] -> [[2, 3, 4]]
    [2, 4]    -> [[2], [4]]
    [4, 2, 3] -> [[4], [2, 3]]
    [3, 2]    -> [[3], [2]]
    """

    groups: list[list[int]] = []

    for column in columns:
        if groups and column == groups[-1][-1] + 1:
            groups[-1].append(column)
        else:
            groups.append([column])

    return groups


def _field(header: str, column_index: int) -> dict[str, Any]:
    return {
        "header": header,
        "column_index": column_index,
        "column": column_letter(column_index),
    }


def _labelled_value(value: Any) -> dict[str, Any]:
    """Describe one normalized cell value (see evaluation._handle_array)."""

    if isinstance(value, dict) and value.get("type") == "error":
        return {
            "value": None,
            "data_type": "error",
            "excel_error": value.get("excel_error"),
        }

    return {
        "value": value,
        "data_type": _handle_scalar(value).get("data_type", "unknown"),
    }


def _error_cell(result: dict[str, Any]) -> dict[str, Any]:
    """Represent a scalar error result as an array error cell."""

    return {"type": "error", **result}


def _group_cells(group: GroupResult) -> list[Any] | None:
    """Return one normalized cell per column of the group.

    Returns None when the result cannot be mapped onto the group's columns
    (for example a multi-row result).
    """

    result = group.result
    width = len(group.columns)

    if result.get("status") == "error":
        if result.get("reason") != "excel_error":
            return None

        return [_error_cell(result)] * width

    if result.get("data_type") == "array":
        rows = result.get("value") or []

        if len(rows) != 1 or len(rows[0]) != width:
            return None

        return list(rows[0])

    # A scalar from a multi-column group happens when XLOOKUP returns its
    # if_not_found value, which is a single value regardless of width.
    return [result.get("value")] * width


def build_fields(
    headers: list[str],
    columns: list[int],
    cells: list[Any],
) -> list[dict[str, Any]]:
    """Label each returned cell with its header, column and data type."""

    return [
        {**_field(header, column), **_labelled_value(cell)}
        for header, column, cell in zip(headers, columns, cells, strict=True)
    ]


def merge_lookup_results(
    headers: list[str],
    columns: list[int],
    groups: list[GroupResult],
) -> dict[str, Any]:
    """Combine per-group evaluations into one lookup result.

    Contract:
    - One group (contiguous request): the evaluator's result is returned
      unchanged (``value``, ``data_type``, ``formula``, ``return_array``,
      ``has_errors``/``cell_errors`` for arrays) plus ``fields`` on success.
    - Several groups: ``data_type`` is ``"array"`` with one row in the
      requested column order, ``formulas`` and ``return_arrays`` list each
      group's formula, and ``fields`` labels every value.
    - If every group fails with the same Excel error (typically #N/A for a
      missing key without a fallback), that error is returned once.
    - A non-Excel failure (evaluation or shape problem) is returned as-is.
    """

    if len(groups) == 1:
        group = groups[0]
        merged: dict[str, Any] = {
            **group.result,
            "formula": group.formula,
            "return_array": group.return_array,
        }

        if group.result.get("status") == "success":
            cells = _group_cells(group)

            if cells is not None:
                merged["fields"] = build_fields(headers, columns, cells)

        return merged

    formulas = [group.formula for group in groups]
    return_arrays = [group.return_array for group in groups]

    # System failures are not Excel cell values; report the first one.
    for group in groups:
        result = group.result
        if result.get("status") == "error" and result.get("reason") != "excel_error":
            return {**result, "formulas": formulas, "return_arrays": return_arrays}

    # Identical Excel errors from every group: report once (e.g. key not found).
    if all(group.result.get("status") == "error" for group in groups):
        codes = {group.result.get("error_code") for group in groups}

        if len(codes) == 1:
            return {
                **groups[0].result,
                "formulas": formulas,
                "return_arrays": return_arrays,
            }

    row: list[Any] = []

    for group in groups:
        cells = _group_cells(group)

        if cells is None:
            return {
                "status": "error",
                "reason": "unexpected_result_shape",
                "formulas": formulas,
                "return_arrays": return_arrays,
            }

        row.extend(cells)

    cell_errors = [
        {"row_offset": 0, "column_offset": offset, **{
            key: value for key, value in cell.items() if key != "type"
        }}
        for offset, cell in enumerate(row)
        if isinstance(cell, dict) and cell.get("type") == "error"
    ]

    combined: dict[str, Any] = {
        "status": "success",
        "data_type": "array",
        "rows": 1,
        "columns": len(row),
        "has_errors": bool(cell_errors),
        "value": [row],
        "fields": build_fields(headers, columns, row),
        "formulas": formulas,
        "return_arrays": return_arrays,
    }

    if cell_errors:
        combined["cell_errors"] = cell_errors

    return combined
