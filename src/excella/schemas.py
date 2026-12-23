from typing import Literal

from pydantic import BaseModel, Field, ConfigDict, field_validator, model_validator
from pydantic.json_schema import SkipJsonSchema


class SheetInfo(BaseModel):
    """Metadata for an Excel worksheet."""

    name: str


class WorkbookInfo(BaseModel):
    """Metadata for an open Excel workbook."""

    id: str
    name: str
    path: str | None = None
    sheets: list[SheetInfo] = Field(default_factory=list)
    active_sheet: str | None = None


class ExcelEnvironment(BaseModel):
    """Snapshot of the currently accessible Excel environment."""

    workbooks: list[WorkbookInfo] = Field(default_factory=list)
    active_workbook_id: str | None = None


class LookupCellReference(BaseModel):
    """Reference to a cell containing the lookup key."""

    model_config = ConfigDict(extra="forbid", strict=True)

    workbook_id: str
    sheet_name: str
    row_index: int = Field(ge=1, le=1048576)
    column_index: int = Field(ge=1, le=16384)


class LookupPlan(BaseModel):
    """Validated source plan returned by plan_lookup."""

    model_config = ConfigDict(extra="forbid", strict=True)

    workbook_id: str
    workbook_name: str
    sheet_name: str

    lookup_column_index: int
    expected_lookup_header: str

    return_column_indices: list[int]
    expected_return_headers: list[str]

    start_row: int
    end_row: int
    return_last_rows: list[int]

    status: Literal["ready"]


class ExecuteLookupArgs(BaseModel):
    """Input arguments for execute_lookup."""

    model_config = ConfigDict(extra="forbid", strict=True)

    plan: LookupPlan

    execution_workbook_id: str
    execution_sheet_name: str

    lookup_value: str | int | float | bool | SkipJsonSchema[None] = Field(
        default=None,
        description="Literal lookup key. Preserve its type: text, number, or Boolean.",
    )
    lookup_cell: LookupCellReference | None = None

    if_not_found: str | int | float | bool | SkipJsonSchema[None] = Field(
        default=None,
        description=(
            "Literal value returned when no match exists, exactly as requested "
            "by the user (text, number, or Boolean). Omit when not requested."
        ),
    )

    match_mode: int = Field(
    default=0,
    description="0 exact, -1 next smaller, 1 next larger, 2 wildcard."
    )

    search_mode: int = Field(
        default=1,
        description="1 first-to-last, -1 last-to-first."
    )

    @field_validator("match_mode")
    @classmethod
    def validate_match_mode(cls, value: int) -> int:
        if value not in (-1, 0, 1, 2):
            raise ValueError("match_mode must be -1, 0, 1, or 2")
        return value

    @field_validator("search_mode")
    @classmethod
    def validate_search_mode(cls, value: int) -> int:
        if value not in (-1, 1):
            raise ValueError("search_mode must be -1 or 1")
        return value

class AddLookupColumnsArgs(BaseModel):
    """Arguments for append-only XLOOKUP enrichment."""

    model_config = ConfigDict(extra="forbid", strict=True)

    plan: LookupPlan

    destination_workbook_id: str
    destination_sheet_name: str

    key_column_index: int = Field(ge=1, le=16384)
    expected_key_header: str

    headers: list[str] | SkipJsonSchema[None] = Field(
        default=None,
        description=(
            "Optional custom destination headers in the requested "
            "return column order. Omit to use source headers."
        ),
    )

    if_not_found: str | int | float | bool | SkipJsonSchema[None] = Field(
        default=None,
        description="Literal fallback value when no match exists.",
    )

    match_mode: int = Field(
        default=0,
        description="0 exact, -1 next smaller, 1 next larger, 2 wildcard.",
    )

    search_mode: int = Field(
        default=1,
        description="1 first-to-last, -1 last-to-first.",
    )

    @field_validator("match_mode")
    @classmethod
    def validate_match_mode(cls, value: int) -> int:
        if value not in (-1, 0, 1, 2):
            raise ValueError("match_mode must be -1, 0, 1, or 2")
        return value

    @field_validator("search_mode")
    @classmethod
    def validate_search_mode(cls, value: int) -> int:
        if value not in (-1, 1):
            raise ValueError("search_mode must be -1 or 1")
        return value

class CreateChartArgs(BaseModel):
    """Arguments for approval-gated native Excel chart creation.

    The model supplies only these planning arguments. Excella derives
    the data range, placement and title itself, so the model never
    passes a computed plan back (see excella.tools.charts).
    """

    model_config = ConfigDict(extra="forbid", strict=True)

    workbook_id: str
    sheet_name: str

    chart_type: Literal["column", "bar", "line", "pie"]

    category_column_index: int = Field(ge=1, le=16384)
    expected_category_header: str

    series_column_indices: list[int] = Field(
        min_length=1,
        max_length=5,
    )

    expected_series_headers: list[str]

    destination: Literal[
        "same_sheet", "new_sheet"
    ] = "same_sheet"

    new_sheet_name: str | SkipJsonSchema[None] = Field(
        default=None,
        description=(
            "Optional name for a new destination worksheet. "
            "Only provide when destination is 'new_sheet'. "
            "Omit entirely when destination is 'same_sheet'."
        ),
    )
    title: str | SkipJsonSchema[None] = Field(
        default=None,
        description=(
            "Optional chart title. Only provide when the user "
            "requested one; otherwise omit it for a default title."
        ),
    )

    @model_validator(mode="after")
    def validate_chart(self) -> "CreateChartArgs":
        indices = self.series_column_indices

        if any(not 1 <= index <= 16384 for index in indices):
            raise ValueError("Invalid series column index")

        if len(indices) != len(self.expected_series_headers):
            raise ValueError("Series header count mismatch")

        if len(set(indices)) != len(indices):
            raise ValueError("Duplicate series columns")

        if self.category_column_index in indices:
            raise ValueError(
                "Category column cannot also be a series column"
            )

        if self.chart_type == "pie" and len(indices) != 1:
            raise ValueError("Pie charts require exactly one series")

        if (
            self.destination == "same_sheet"
            and self.new_sheet_name is not None
        ):
            raise ValueError(
                "New worksheet name requires new_sheet destination"
            )

        return self


class ChartPlan(BaseModel):
    """Internal chart proposal: computed by Excella, shown for approval.

    Never part of a tool schema, so the model cannot supply or edit it.
    """

    model_config = ConfigDict(extra="forbid", strict=True)

    request: CreateChartArgs
    workbook_name: str

    start_row: int = Field(ge=2, le=2)
    end_row: int = Field(ge=2, le=1048576)

    # Shown in the approval so the user can spot a header or totals row
    # inside the charted range. Rows are never silently excluded.
    first_category: str
    last_category: str

    destination_sheet_name: str
    destination_address: str

    chart_title: str

    status: Literal["ready"]
