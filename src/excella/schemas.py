from pydantic import BaseModel, Field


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
