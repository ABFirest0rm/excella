"""Unit tests: system prompt construction (previously a print-only script)."""

from excella.prompts import BASE_PROMPT, build_system_prompt
from excella.schemas import ExcelEnvironment, SheetInfo, WorkbookInfo


def environment() -> ExcelEnvironment:
    return ExcelEnvironment(
        active_workbook_id="1:Sales.xlsx",
        workbooks=[
            WorkbookInfo(
                id="1:Sales.xlsx",
                name="Sales.xlsx",
                sheets=[SheetInfo(name="Orders"), SheetInfo(name="Product Catalogue")],
                active_sheet="Product Catalogue",
            ),
            WorkbookInfo(
                id="1:HR.xlsx",
                name="HR.xlsx",
                sheets=[SheetInfo(name="Employee's Master")],
                active_sheet="Employee's Master",
            ),
        ],
    )


def test_prompt_lists_workbooks_sheets_and_active_markers():
    prompt = build_system_prompt(environment())

    assert prompt.startswith(BASE_PROMPT)
    assert "- Sales.xlsx (ID: 1:Sales.xlsx) [ACTIVE WORKBOOK]" in prompt
    assert "- HR.xlsx (ID: 1:HR.xlsx)" in prompt
    assert "HR.xlsx (ID: 1:HR.xlsx) [ACTIVE WORKBOOK]" not in prompt
    assert "    - Product Catalogue [ACTIVE SHEET]" in prompt
    assert "    - Orders\n" in prompt


def test_prompt_without_workbooks():
    prompt = build_system_prompt(ExcelEnvironment())

    assert prompt.endswith("No Excel workbooks are currently open.")


def test_prompt_documents_new_capabilities():
    # Guards the agreed prompt changes from accidental removal.
    assert "COUNTA" in BASE_PROMPT
    assert "fields" in BASE_PROMPT
    assert "ask the user which one" in BASE_PROMPT
    assert "Never substitute a different column, operation" in BASE_PROMPT
    # The rule now enforced in code must not come back.
    assert "Never submit a noncontiguous plan" not in BASE_PROMPT


def test_prompt_encourages_combined_column_search():
    assert "^(Month|Sales|Expenses)$" in BASE_PROMPT
    assert "Escape regex special characters" in BASE_PROMPT
    assert "confirm that every requested header was" in BASE_PROMPT


def test_prompt_describes_single_chart_tool():
    assert "call create_chart once per chart" in BASE_PROMPT
    assert "Other existing worksheets are unsupported" in BASE_PROMPT
    # The model no longer plans charts or passes plans back.
    assert "plan_chart" not in BASE_PROMPT
    assert "complete ready plan to create_chart" not in BASE_PROMPT


def test_prompt_uses_other_locations_without_searching_again():
    assert "use them directly rather than searching" in BASE_PROMPT
    assert "When the user names a worksheet, always pass it as sheet_name" in BASE_PROMPT
    assert "rules below for ambiguous matches apply to\n  them too" in BASE_PROMPT


def test_prompt_separates_rejection_from_changed_data():
    assert "CANCELLATIONS:" in BASE_PROMPT
    assert "the user did not decline" in BASE_PROMPT
