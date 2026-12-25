"""Native Excel charts: one approval-gated tool with deterministic planning.

create_chart runs three stages for each chart:

1. Plan, inside a LangGraph @task so the result is checkpointed: validate
   the source columns and choose a free destination (build_chart_plan).
2. interrupt(): show the plan and wait for the user's decision.
3. After approval only: revalidate the approved source range and
   destination against the live workbook, then create the chart
   (execute_chart_plan).

The model supplies only planning arguments. It never receives or passes
back a computed plan, so it cannot alter the range or placement the user
approves.
"""

import math
from datetime import datetime, time

from excella.tools.cells import CHANGED_MESSAGE, DECLINED_MESSAGE
from excella.schemas import (
    ChartPlan,
    CreateChartArgs,
)
from excella.tools.aggregations import validate_column_header
from excella.excel.errors import is_excel_error
from excella.excel.undo_actions import record_chart
from excella.undo import history
from langgraph.func import task
from langgraph.types import interrupt
from langgraph.errors import GraphInterrupt

from typing import Literal

import xlwings as xw
from langchain_core.tools import tool
from excella.excel.references import (
    format_cell_reference,
    format_range_reference,
)

MAX_CHART_POINTS = 10_000

CHART_WIDTH_COLUMNS = 8
CHART_HEIGHT_ROWS = 16
MAX_PLACEMENT_ATTEMPTS = 60

CHART_TYPES = {
    "column": 51,
    "bar": 57,
    "line": 4,
    "pie": 5,
}

MAX_CATEGORY_LABEL_LENGTH = 60

def last_data_row(sheet, column_index: int) -> int:
    last_row = sheet.cells.last_cell.row
    bottom = sheet.cells(last_row, column_index)

    if bottom.formula not in (None, ""):
        return last_row

    return bottom.end("up").row


def read_column_values(
    sheet,
    column_index: int,
    start_row: int,
    end_row: int,
) -> list:
    values = sheet.range(
        (start_row, column_index),
        (end_row, column_index),
    ).api.Value2

    if isinstance(values, tuple):
        return [row[0] for row in values]

    return [values]


def category_label(sheet, row: int, column: int) -> str:
    """Readable text of one category cell, for the approval preview.

    Built from the cell's value, not its displayed text, so column width
    ("####") and number formats cannot change it between planning and
    the post-approval check.
    """

    value = sheet.range((row, column)).value

    if isinstance(value, datetime):
        if value.time() == time(0, 0):
            label = value.date().isoformat()
        else:
            label = value.isoformat(sep=" ")

    elif isinstance(value, float) and value.is_integer():
        label = str(int(value))

    else:
        label = str(value)

    if len(label) > MAX_CATEGORY_LABEL_LENGTH:
        label = label[:MAX_CATEGORY_LABEL_LENGTH - 3] + "..."

    return label


def inspect_chart_source(
    sheet,
    request: CreateChartArgs,
) -> dict:
    """Validate chart source columns without modifying Excel."""

    columns = [
        (
            request.category_column_index,
            request.expected_category_header,
        ),
        *zip(
            request.series_column_indices,
            request.expected_series_headers,
        ),
    ]

    # Validate actual headers.
    for index, expected in columns:
        actual = sheet.cells(1, index).value

        if not validate_column_header(actual, expected):
            return {
                "status": "error",
                "reason": "header_mismatch",
                "column_index": index,
            }

    # Determine the category data extent.
    end_row = last_data_row(
        sheet, request.category_column_index
    )

    if end_row < 2:
        return {
            "status": "error",
            "reason": "no_category_data",
        }

    if end_row - 1 > MAX_CHART_POINTS:
        return {
            "status": "error",
            "reason": "too_many_chart_points",
        }

    # Require all series to have matching extents.
    for index in request.series_column_indices:
        if last_data_row(sheet, index) != end_row:
            return {
                "status": "error",
                "reason": "unequal_column_lengths",
                "column_index": index,
            }

    # Validate category values.
    categories = read_column_values(
        sheet,
        request.category_column_index,
        2,
        end_row,
    )

    for row, value in enumerate(categories, start=2):
        if (
            is_excel_error(value)
            or value is None
            or isinstance(value, bool)
            or (
                isinstance(value, str)
                and not value.strip()
            )
        ):
            return {
                "status": "error",
                "reason": "invalid_category_value",
                "row": row,
            }

    # Validate numeric series.
    for index in request.series_column_indices:
        values = read_column_values(
            sheet, index, 2, end_row
        )

        for row, value in enumerate(values, start=2):
            if (
                is_excel_error(value)
                or type(value) not in (int, float)
                or not math.isfinite(value)
            ):
                return {
                    "status": "error",
                    "reason": "invalid_series_value",
                    "column_index": index,
                    "row": row,
                }

        if request.chart_type == "pie":
            if any(value < 0 for value in values):
                return {
                    "status": "error",
                    "reason": "negative_pie_value",
                }

            if not any(value > 0 for value in values):
                return {
                    "status": "error",
                    "reason": "all_zero_pie_values",
                }

    # First and last labels let the user spot a header or totals row
    # inside the range. The range itself is never trimmed.
    return {
        "status": "ready",
        "start_row": 2,
        "end_row": end_row,
        "point_count": end_row - 1,
        "first_category": category_label(
            sheet, 2, request.category_column_index
        ),
        "last_category": category_label(
            sheet, end_row, request.category_column_index
        ),
    }


def rightmost_data_column(sheet) -> int:
    found = sheet.cells.api.Find(
        What="*",
        After=sheet.range("A1").api,
        LookIn=-4123,
        LookAt=2,
        SearchOrder=2,
        SearchDirection=2,
        MatchCase=False,
        MatchByte=False,
        SearchFormat=False,
    )

    return int(found.Column) if found is not None else 0


def is_chart_area_available(sheet, area) -> bool:
    counta = sheet.book.app.api.WorksheetFunction.CountA

    if counta(area.api) != 0:
        return False

    # Reject merged cells and hidden rows or columns.
    if area.api.MergeCells is not False:
        return False

    if area.api.EntireRow.Hidden is not False:
        return False

    if area.api.EntireColumn.Hidden is not False:
        return False

    left = area.left
    top = area.top
    right = left + area.width
    bottom = top + area.height

    shapes = sheet.api.Shapes

    for i in range(1, shapes.Count + 1):
        shape = shapes.Item(i)

        if (
            left < shape.Left + shape.Width
            and right > shape.Left
            and top < shape.Top + shape.Height
            and bottom > shape.Top
        ):
            return False

    return True


def find_chart_placement(sheet) -> str | None:
    column = rightmost_data_column(sheet) + 2
    end_column = column + CHART_WIDTH_COLUMNS - 1

    if end_column > 16384:
        return None

    for attempt in range(MAX_PLACEMENT_ATTEMPTS):
        row = 2 + attempt * (CHART_HEIGHT_ROWS + 1)

        area = sheet.range(
            (row, column),
            (row + CHART_HEIGHT_ROWS - 1, end_column),
        )

        if is_chart_area_available(sheet, area):
            return area.address

    return None

def resolve_new_sheet_name(
    workbook,
    requested_name: str | None,
) -> str:
    sheets = workbook.api.Sheets

    existing_names = {
        sheets.Item(i).Name.casefold()
        for i in range(1, sheets.Count + 1)
    }

    if requested_name is not None:
        if (
            not requested_name.strip()
            or len(requested_name) > 31
            or any(c in requested_name for c in r"[]:*?/\\" )
            or requested_name.startswith("'")
            or requested_name.endswith("'")
            or requested_name.casefold() == "history"
        ):
            raise ValueError("Invalid worksheet name")

        if requested_name.casefold() in existing_names:
            raise ValueError("Worksheet name already exists")

        return requested_name

    if "chart" not in existing_names:
        return "Chart"

    suffix = 2

    while f"chart {suffix}" in existing_names:
        suffix += 1

    return f"Chart {suffix}"

def inspect_chart_destination(
    workbook,
    sheet,
    request: CreateChartArgs,
) -> dict:
    if request.destination == "new_sheet":
        if workbook.api.ProtectStructure:
            return {
                "status": "error",
                "reason": "protected_workbook_structure",
            }

        try:
            name = resolve_new_sheet_name(
                workbook,
                request.new_sheet_name,
            )
        except ValueError as exc:
            return {
                "status": "error",
                "reason": "invalid_destination_sheet",
                "message": str(exc),
            }

        return {
            "status": "ready",
            "destination_sheet_name": name,
            "destination_address": "$B$2:$I$17",
        }

    if (
        sheet.api.ProtectContents
        or sheet.api.ProtectDrawingObjects
    ):
        return {
            "status": "error",
            "reason": "protected_destination_sheet",
        }

    if sheet.api.Visible != -1:
        return {
            "status": "error",
            "reason": "hidden_destination_sheet",
        }

    address = find_chart_placement(sheet)

    if address is None:
        return {
            "status": "error",
            "reason": "no_available_chart_location",
        }

    return {
        "status": "ready",
        "destination_sheet_name": sheet.name,
        "destination_address": address,
    }

def build_chart_plan(request: CreateChartArgs) -> dict:
    """Validate the source and choose a destination for one chart.

    Read-only: never modifies the workbook. Returns a ChartPlan dump
    with status "ready", or an error dict.

    Assumes headers are in row 1 and data starts in row 2.
    """

    try:
        pid, workbook_name = request.workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]
        sheet = workbook.sheets[request.sheet_name]

        source = inspect_chart_source(sheet, request)

        if source["status"] != "ready":
            return source

        target = inspect_chart_destination(
            workbook,
            sheet,
            request,
        )

        if target["status"] != "ready":
            return target

        chart_title = request.title or (
            f"{', '.join(request.expected_series_headers)} "
            f"by {request.expected_category_header}"
        )

        plan = ChartPlan(
            request=request,
            workbook_name=workbook.name,
            start_row=source["start_row"],
            end_row=source["end_row"],
            first_category=source["first_category"],
            last_category=source["last_category"],
            destination_sheet_name=target[
                "destination_sheet_name"
            ],
            destination_address=target[
                "destination_address"
            ],
            chart_title=chart_title,
            status="ready",
        )

        return plan.model_dump(exclude_none=True)

    except Exception as exc:
        return {
            "status": "error",
            "reason": "excel_inspection_failed",
            "message": str(exc),
        }


def verify_chart_series(
    series,
    source_sheet,
    plan: ChartPlan,
    column_index: int,
    series_index: int,
) -> bool:
    header_ref = format_cell_reference(
        1,
        column_index,
        absolute_row=True,
        absolute_column=True,
        sheet_name=source_sheet.name,
    )

    def data_reference(column: int) -> str:
        if plan.start_row == plan.end_row:
            return format_cell_reference(
                plan.start_row,
                column,
                absolute_row=True,
                absolute_column=True,
                sheet_name=source_sheet.name,
            )

        return format_range_reference(
            plan.start_row,
            column,
            plan.end_row,
            column,
            start_absolute_row=True,
            start_absolute_column=True,
            end_absolute_row=True,
            end_absolute_column=True,
            sheet_name=source_sheet.name,
        )

    category_ref = data_reference(
        plan.request.category_column_index
    )

    values_ref = data_reference(column_index)

    expected = (
        f"=SERIES({header_ref},{category_ref},"
        f"{values_ref},{series_index})"
    )

    quoted_sheet = (
        "'" + source_sheet.name.replace("'", "''") + "'!"
    )

    unquoted = expected.replace(
        quoted_sheet,
        f"{source_sheet.name}!",
    )

    return series.Formula in (expected, unquoted)

def create_native_chart(
    source_sheet,
    destination_sheet,
    plan: ChartPlan,
) -> dict:
    """Create a native Excel chart from an approved plan.

    Internal helper. Do not expose directly as an agent tool.
    """

    chart_object = None

    try:
        area = destination_sheet.range(
            plan.destination_address
        )

        chart_object = destination_sheet.api.ChartObjects().Add(
            area.left,
            area.top,
            area.width,
            area.height,
        )

        chart = chart_object.Chart
        expected_type = CHART_TYPES[plan.request.chart_type]

        chart.ChartType = expected_type

        # Remove automatically inferred series, if any.
        for i in range(
            chart.SeriesCollection().Count, 0, -1
        ):
            chart.SeriesCollection(i).Delete()

        category_range = source_sheet.range(
            (plan.start_row, plan.request.category_column_index),
            (plan.end_row, plan.request.category_column_index),
        )

        # Explicitly construct each series.
        for column_index in plan.request.series_column_indices:
            series = chart.SeriesCollection().NewSeries()

            header_ref = format_cell_reference(
                1,
                column_index,
                absolute_row=True,
                absolute_column=True,
                sheet_name=source_sheet.name,
            )

            values_range = source_sheet.range(
                (plan.start_row, column_index),
                (plan.end_row, column_index),
            )

            series.Name = f"={header_ref}"
            series.XValues = category_range.api
            series.Values = values_range.api

        chart.HasTitle = True
        chart.ChartTitle.Text = plan.chart_title

        chart.HasLegend = (
            plan.request.chart_type == "pie"
            or len(plan.request.series_column_indices) > 1
        )

        # Verify chart type.
        if chart.ChartType != expected_type:
            raise RuntimeError("Chart type verification failed")

        # Verify series count.
        if chart.SeriesCollection().Count != len(
            plan.request.series_column_indices
        ):
            raise RuntimeError("Series count verification failed")

        # Verify series references.
        for order, column_index in enumerate(
            plan.request.series_column_indices,
            start=1,
        ):
            if not verify_chart_series(
                chart.SeriesCollection(order),
                source_sheet,
                plan,
                column_index,
                order,
            ):
                raise RuntimeError(
                    f"Series {order} verification failed"
                )

        return {
            "status": "success",
            "chart_name": chart_object.Name,
            "chart_type": plan.request.chart_type,
            "chart_title": plan.chart_title,
            "sheet_name": destination_sheet.name,
            "address": plan.destination_address,
            "series_count": chart.SeriesCollection().Count,
        }

    except Exception as exc:
        cleanup_status = "not_attempted"

        if chart_object is not None:
            try:
                chart_object.Delete()
                cleanup_status = "success"
            except Exception:
                cleanup_status = "failed"

        return {
            "status": "error",
            "reason": "chart_creation_failed",
            "message": str(exc),
            "cleanup_status": cleanup_status,
        }

@task
def plan_chart_task(request: dict) -> dict:
    """Checkpointed planning step for create_chart.

    LangGraph re-runs a tool from the top when it resumes after
    interrupt(). Because this is a @task, the resumed run gets the saved
    plan back instead of planning again, so the plan executed is exactly
    the plan the user saw. Changes made while approval was pending are
    caught by execute_chart_plan's revalidation, never by re-planning.
    """

    return build_chart_plan(CreateChartArgs.model_validate(request))


def approval_request(plan: ChartPlan) -> dict:
    """The interrupt payload: everything the user needs to decide."""

    request = plan.request

    return {
        "type": "chart_creation_approval",
        "workbook_id": request.workbook_id,
        "source_sheet": request.sheet_name,
        "destination_sheet": plan.destination_sheet_name,
        "address": plan.destination_address,
        "chart_type": request.chart_type,
        "chart_title": plan.chart_title,
        "category": request.expected_category_header,
        "category_column": request.category_column_index,
        "first_category": plan.first_category,
        "last_category": plan.last_category,
        "point_count": plan.end_row - plan.start_row + 1,
        "series": request.expected_series_headers,
        "series_columns": request.series_column_indices,
        "start_row": plan.start_row,
        "end_row": plan.end_row,
        "will_create_sheet": request.destination == "new_sheet",
    }


def execute_chart_plan(plan: ChartPlan) -> dict:
    """Revalidate an approved plan against the live workbook, then create it.

    Runs only after approval. The workbook may have changed while the
    user was deciding, so the approved source range and destination are
    checked again. Any difference cancels instead of re-planning.
    """

    request = plan.request
    write_attempted = False

    try:
        # Resolve the original workbook and source worksheet.
        pid, workbook_name = request.workbook_id.split(":", 1)

        app = xw.apps[int(pid)]
        workbook = app.books[workbook_name]

        source = workbook.sheets[request.sheet_name]

        # Revalidate the approved source range, including the category
        # labels the user saw in the approval.
        current_source = inspect_chart_source(source, request)

        if (
            current_source["status"] != "ready"
            or current_source["start_row"] != plan.start_row
            or current_source["end_row"] != plan.end_row
            or current_source["first_category"] != plan.first_category
            or current_source["last_category"] != plan.last_category
        ):
            return {
                "status": "cancelled",
                "reason": "chart_source_changed",
                "message": CHANGED_MESSAGE,
            }

        # Revalidate only the approved destination.
        if request.destination == "same_sheet":
            area = source.range(plan.destination_address)

            if (
                source.api.ProtectContents
                or source.api.ProtectDrawingObjects
                or source.api.Visible != -1
                or not is_chart_area_available(source, area)
            ):
                return {
                    "status": "cancelled",
                    "reason": "chart_destination_changed",
                    "message": CHANGED_MESSAGE,
                }

        else:
            if workbook.api.ProtectStructure:
                return {
                    "status": "cancelled",
                    "reason": "protected_workbook_structure",
                    "message": CHANGED_MESSAGE,
                }

            try:
                resolve_new_sheet_name(
                    workbook,
                    plan.destination_sheet_name,
                )
            except ValueError:
                return {
                    "status": "cancelled",
                    "reason": "chart_destination_changed",
                    "message": CHANGED_MESSAGE,
                }

        write_attempted = True

        if request.destination == "new_sheet":
            destination = workbook.sheets.add(
                plan.destination_sheet_name,
                after=source,
            )
        else:
            destination = source

        result = create_native_chart(
            source,
            destination,
            plan,
        )

        result["new_sheet_created"] = (
            request.destination == "new_sheet"
        )

        if result["status"] != "success":
            result["workbook_may_be_modified"] = True

            if result["new_sheet_created"]:
                result["worksheet_cleanup_status"] = (
                    "retained_for_safety"
                )

        return result

    except Exception as exc:
        return {
            "status": "error",
            "reason": "chart_operation_failed",
            "message": str(exc),
            "workbook_may_be_modified": write_attempted,
        }


@tool(args_schema=CreateChartArgs)
def create_chart(
    workbook_id: str,
    sheet_name: str,
    chart_type: Literal["column", "bar", "line", "pie"],
    category_column_index: int,
    expected_category_header: str,
    series_column_indices: list[int],
    expected_series_headers: list[str],
    destination: Literal[
        "same_sheet", "new_sheet"
    ] = "same_sheet",
    new_sheet_name: str | None = None,
    title: str | None = None,
) -> dict:
    """Create a native editable Excel chart from existing columns.

    Validates the source columns, chooses a free location and asks the
    user to approve before creating anything. Supports column, bar,
    line and pie charts linked to the source cells.

    Call once per chart. Several calls run one after another, each with
    its own approval and placement.

    The chart is placed on the source worksheet (same_sheet) or on a new
    worksheet (new_sheet). Other existing worksheets are unsupported.

    Assumes headers are in row 1 and data starts in row 2. Charts the
    rows as they are: never aggregates, groups or removes rows.
    """

    try:
        request = CreateChartArgs(
            workbook_id=workbook_id,
            sheet_name=sheet_name,
            chart_type=chart_type,
            category_column_index=category_column_index,
            expected_category_header=expected_category_header,
            series_column_indices=series_column_indices,
            expected_series_headers=expected_series_headers,
            destination=destination,
            new_sheet_name=new_sheet_name,
            title=title,
        )

        # 1. Plan once; checkpointed across the approval interrupt.
        planned = plan_chart_task(
            request.model_dump(exclude_none=True)
        ).result()

        if planned["status"] != "ready":
            return planned

        plan = ChartPlan.model_validate(planned)

        # 2. Request approval for this exact plan.
        approved = interrupt(approval_request(plan))

        if approved is not True:
            return {
                "status": "cancelled",
                "reason": "chart_creation_rejected",
                "message": DECLINED_MESSAGE,
            }

        # 3. Revalidate against the live workbook and create.
        history.begin("Creating a chart")
        result = execute_chart_plan(plan)

        if result["status"] == "success":
            record_chart(
                request.workbook_id,
                request.sheet_name,
                result,
                planned,
                lambda: execute_chart_plan(plan),
            )
        elif result.get("workbook_may_be_modified"):
            history.invalidate("A chart failed after changing the workbook.")
        else:
            history.unchanged()

        return result

    except GraphInterrupt:
        raise

    except Exception as exc:
        # Everything before execute_chart_plan is read-only, and
        # execute_chart_plan reports its own failures.
        return {
            "status": "error",
            "reason": "chart_operation_failed",
            "message": str(exc),
            "workbook_may_be_modified": False,
        }


create_chart.handle_validation_error = lambda error: str(error)
