
from typing import Any, Literal
from pydantic import BaseModel, Field


# ---------- Excel Discovery ----------

class SheetInfo(BaseModel):
    name: str
    visible: bool
    is_active: bool


class WorkbookInfo(BaseModel):
    name: str
    fullname: str
    sheets: list[SheetInfo] = Field(default_factory=list)


class ExcelInstance(BaseModel):
    pid: int
    workbooks: list[WorkbookInfo] = Field(default_factory=list)


class ExcelEnvironment(BaseModel):
    instances: list[ExcelInstance] = Field(default_factory=list)


# ---------- Sheet Inspection ----------

class ColumnInfo(BaseModel):
    name: str
    letter: str
    index: int
    last_filled_row: int
    last_cell_address: str | None = None
    last_cell_formula: str | None = None


class SheetInspection(BaseModel):
    workbook: str
    sheet: str
    used_range: str
    header_row: int
    columns: list[ColumnInfo] = Field(default_factory=list)


class AggregationResult(BaseModel):
    status: Literal[
        "already_exists",
        "created",
        "replaced",
        "conflict",
    ]
    changed: bool

    workbook: str
    sheet: str
    operation: Literal["SUM", "AVERAGE", "COUNT"]
    column: str
    source: str
    destination: str

    formula: str
    actual: Any = None
    excel_result_ok: bool | None = None

    existing_content: Any = None
    previous_formula: str | None = None
    excluded_summaries: list[dict[str, str]] = Field(
        default_factory=list
    )

    message: str
