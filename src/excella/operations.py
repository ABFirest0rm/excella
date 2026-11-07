
import math
import re
from typing import Literal

import xlwings as xw

from excella.excel import inspect_sheet_data
from excella.schemas import AggregationResult


EXCEL_ERRORS = {
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!",
    "#NAME?", "#NUM!", "#N/A", "#SPILL!",
    "#CALC!", "#GETTING_DATA",
}

AGGREGATIONS = {"SUM", "AVERAGE", "COUNT"}


def find_trailing_summaries(
    sheet: xw.Sheet,
    column_letter: str,
    start_row: int,
    last_row: int,
) -> tuple[int, list[dict]]:
    """
    Identify consecutive aggregation formulas at the bottom
    of a column that all reference the same original range.

    Returns:
        last_data_row, summaries
    """

    pattern = (
        r"\s*=\s*(SUM|AVERAGE|COUNT)\s*\(\s*"
        r"\$?([A-Z]{1,3})\$?(\d+)\s*:\s*"
        r"\$?([A-Z]{1,3})\$?(\d+)\s*\)\s*"
    )

    def parse_formula(row: int):
        formula = sheet.range(
            f"{column_letter}{row}"
        ).formula

        if not isinstance(formula, str):
            return None

        return re.fullmatch(
            pattern,
            formula,
            flags=re.IGNORECASE,
        )

    # The last occupied cell provides a possible
    # boundary for the original data.
    match = parse_formula(last_row)

    if match is None:
        return last_row, []

    _, first_col, first_row, second_col, data_end = (
        match.groups()
    )

    first_row = int(first_row)
    data_end = int(data_end)

    if (
        first_col.upper() != column_letter.upper()
        or second_col.upper() != column_letter.upper()
        or first_row != start_row
        or not start_row <= data_end < last_row
    ):
        return last_row, []

    source_address = (
        f"{column_letter}{start_row}:"
        f"{column_letter}{data_end}"
    )

    summaries = []

    # Validate every cell between the inferred end
    # of the data and the last occupied row.
    for row in range(data_end + 1, last_row + 1):
        current = sheet.range(f"{column_letter}{row}")
        current_match = parse_formula(row)

        if current_match is None:
            raise ValueError(
                "Ambiguous summary area. Cannot safely "
                "identify the original data range."
            )

        op, col1, row1, col2, row2 = (
            current_match.groups()
        )

        if (
            col1.upper() != column_letter.upper()
            or col2.upper() != column_letter.upper()
            or int(row1) != start_row
            or int(row2) != data_end
        ):
            raise ValueError(
                "Existing summaries reference different ranges."
            )

        summaries.append({
            "cell": current.address.replace("$", ""),
            "operation": op.upper(),
            "formula": current.formula,
            "source": source_address,
        })

    return data_end, summaries


def write_aggregation(
    sheet: xw.Sheet,
    operation: Literal["SUM", "AVERAGE", "COUNT"],
    column_name: str,
    target_cell: str | None = None,
    overwrite_allowed: bool = False,
) -> AggregationResult:
    """
    Safely reuse, create, or replace an Excel aggregation.

    Excel performs the calculation. Python checks the
    resulting value but does not calculate it independently.

    All normal outcomes use the AggregationResult schema.
    """

    # 1. Validate the requested operation.
    operation = operation.upper()

    if operation not in AGGREGATIONS:
        raise ValueError(
            f"Unsupported aggregation: {operation}"
        )

    # 2. Find the requested column.
    inspection = inspect_sheet_data(sheet)

    matches = [
        col for col in inspection.columns
        if col.name.casefold() == column_name.casefold()
    ]

    if len(matches) != 1:
        raise ValueError(
            f"Expected one column named '{column_name}', "
            f"found {len(matches)}."
        )

    col = matches[0]

    start_row = inspection.header_row + 1
    last_filled_row = col.last_filled_row

    if last_filled_row < start_row:
        raise ValueError(
            "The selected column has no data."
        )

    # 3. Determine the original source range.
    end_row, summaries = find_trailing_summaries(
        sheet=sheet,
        column_letter=col.letter,
        start_row=start_row,
        last_row=last_filled_row,
    )

    source_address = (
        f"{col.letter}{start_row}:{col.letter}{end_row}"
    )

    formula = f"={operation}({source_address})"

    # Find an existing calculation of the same type
    # over the same original data.
    matching_summary = next(
        (
            summary for summary in summaries
            if summary["operation"] == operation
            and summary["source"].upper()
            == source_address.upper()
        ),
        None,
    )

    # One result constructor for every normal outcome.
    def result(
        *,
        status: Literal[
            "already_exists", "created", "replaced", "conflict"
        ],
        changed: bool,
        destination: str,
        message: str,
        actual=None,
        excel_result_ok: bool | None = None,
        existing_content=None,
        previous_formula: str | None = None,
    ) -> AggregationResult:
        return AggregationResult(
            status=status,
            changed=changed,
            workbook=sheet.book.name,
            sheet=sheet.name,
            operation=operation,
            column=column_name,
            source=source_address,
            destination=destination,
            formula=formula,
            actual=actual,
            excel_result_ok=excel_result_ok,
            existing_content=existing_content,
            previous_formula=previous_formula,
            excluded_summaries=summaries,
            message=message,
        )

    # Read Excel's calculated result and check for errors.
    # This is NOT an independent Python calculation.
    def read_excel_result(cell: xw.Range):
        value = cell.options(err_to_str=True).value

        if (
            isinstance(value, str)
            and value.upper() in EXCEL_ERRORS
        ):
            return value, False

        valid_number = (
            isinstance(value, (int, float))
            and not isinstance(value, bool)
            and math.isfinite(value)
        )

        return value, valid_number

    # 4. Reuse an existing summary when the user
    # did not specify a particular destination.
    if target_cell is None and matching_summary is not None:
        address = matching_summary["cell"]
        existing_cell = sheet.range(address)

        actual, ok = read_excel_result(existing_cell)

        message = (
            f"{operation} already exists in {address}. "
            f"Excel returned {actual!r}. "
            + (
                "The result is numeric and contains no Excel error."
                if ok
                else "Excel did not return a usable numeric result."
            )
            + " No changes were made."
        )

        return result(
            status="already_exists",
            changed=False,
            destination=address,
            actual=actual,
            excel_result_ok=ok,
            message=message,
        )

    # 5. Choose the destination.
    if target_cell is None:
        target_cell = f"{col.letter}{last_filled_row + 1}"

    target_cell = target_cell.strip().upper()

    if not re.fullmatch(
        r"[A-Z]{1,3}[1-9]\d*",
        target_cell,
    ):
        raise ValueError(
            "Invalid destination cell address."
        )

    target = sheet.range(target_cell)

    # Protect the source column's header and data.
    if (
        target.column == col.index
        and target.row <= end_row
    ):
        raise ValueError(
            "Destination overlaps the source column's "
            "header or data."
        )

    # 6. Inspect the destination.
    existing_content = target.formula
    occupied = existing_content not in (None, "")

    recognized_summary = next(
        (
            summary for summary in summaries
            if summary["cell"] == target_cell
        ),
        None,
    )

    # Normalize simple formula differences, such as
    # absolute references and letter capitalization.
    def normalized_formula(text: str) -> str:
        return re.sub(
            r"\s+", "", text.replace("$", "")
        ).upper()

    # The exact requested calculation is already here.
    if (
        occupied
        and isinstance(existing_content, str)
        and normalized_formula(existing_content)
        == normalized_formula(formula)
    ):
        actual, ok = read_excel_result(target)

        message = (
            f"{target_cell} already contains {formula}. "
            f"Excel returned {actual!r}. "
            + (
                "The result is numeric and contains no Excel error."
                if ok
                else "Excel did not return a usable numeric result."
            )
            + " No changes were made."
        )

        return result(
            status="already_exists",
            changed=False,
            destination=target_cell,
            actual=actual,
            excel_result_ok=ok,
            message=message,
        )

    # 7. Protect occupied cells.
    # Only a recognized existing summary can be replaced.
    if occupied and (
        not overwrite_allowed
        or recognized_summary is None
    ):
        return result(
            status="conflict",
            changed=False,
            destination=target_cell,
            existing_content=existing_content,
            excel_result_ok=None,
            message=(
                f"Cannot write {formula} to {target_cell}: "
                f"the cell already contains "
                f"{existing_content!r}. "
                "No changes were made. Choose an empty "
                "destination or explicitly request replacement "
                "of a recognized summary."
            ),
        )

    previous_formula = (
        existing_content if occupied else None
    )

    # 8. Recheck the live cell before changing it.
    if target.formula != existing_content:
        return result(
            status="conflict",
            changed=False,
            destination=target_cell,
            existing_content=target.formula,
            excel_result_ok=None,
            message=(
                f"{target_cell} changed after inspection. "
                "The write was cancelled to avoid "
                "overwriting unexpected content."
            ),
        )

    # 9. Write the formula to Excel.
    target.formula = formula

    # Excel calculates it; Python checks the returned value.
    actual, ok = read_excel_result(target)

    status = "replaced" if occupied else "created"

    message = (
        f"{status.capitalize()} {operation} in {target_cell} "
        f"using {source_address}. "
        f"Excel returned {actual!r}. "
        + (
            "The result is numeric and contains no Excel error."
            if ok
            else "Excel did not return a usable numeric result. "
                 "The written formula should be reviewed."
        )
    )

    return result(
        status=status,
        changed=True,
        destination=target_cell,
        actual=actual,
        excel_result_ok=ok,
        previous_formula=previous_formula,
        message=message,
    )
