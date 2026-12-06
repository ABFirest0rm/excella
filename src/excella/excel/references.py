from excella.tools.aggregations import column_letter


def _qualify_reference(
    reference: str,
    sheet_name: str | None = None,
    workbook_name: str | None = None,
) -> str:
    """Add optional worksheet and workbook qualifiers."""

    if workbook_name is not None and not sheet_name:
        raise ValueError("Workbook reference requires a sheet name.")

    if sheet_name is None:
        return reference

    qualifier = sheet_name

    if workbook_name is not None:
        qualifier = f"[{workbook_name}]{sheet_name}"

    qualifier = qualifier.replace("'", "''")

    return f"'{qualifier}'!{reference}"


def format_cell_reference(
    row_index: int,
    column_index: int,
    *,
    absolute_row: bool = False,
    absolute_column: bool = False,
    sheet_name: str | None = None,
    workbook_name: str | None = None,
) -> str:
    """Construct an Excel reference to a single cell."""

    if not 1 <= row_index <= 1048576:
        raise ValueError("Invalid row index.")

    if not 1 <= column_index <= 16384:
        raise ValueError("Invalid column index.")

    column = column_letter(column_index)

    row_prefix = "$" if absolute_row else ""
    column_prefix = "$" if absolute_column else ""

    reference = (
        f"{column_prefix}{column}"
        f"{row_prefix}{row_index}"
    )

    return _qualify_reference(
        reference,
        sheet_name,
        workbook_name,
    )


def format_range_reference(
    start_row: int,
    start_column: int,
    end_row: int,
    end_column: int,
    *,
    start_absolute_row: bool = False,
    start_absolute_column: bool = False,
    end_absolute_row: bool = False,
    end_absolute_column: bool = False,
    sheet_name: str | None = None,
    workbook_name: str | None = None,
) -> str:
    """Construct an Excel reference to a rectangular range."""

    if start_row > end_row:
        raise ValueError("Start row exceeds end row.")

    if start_column > end_column:
        raise ValueError("Start column exceeds end column.")

    start = format_cell_reference(
        row_index=start_row,
        column_index=start_column,
        absolute_row=start_absolute_row,
        absolute_column=start_absolute_column,
    )

    end = format_cell_reference(
        row_index=end_row,
        column_index=end_column,
        absolute_row=end_absolute_row,
        absolute_column=end_absolute_column,
    )

    return _qualify_reference(
        f"{start}:{end}",
        sheet_name,
        workbook_name,
    )