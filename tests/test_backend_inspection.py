"""
Exercises inspect_sheet_data() purely through FakeBackend - no Excel
needed. This is the whole point of the SheetBackend protocol: the
same inspect_sheet_data() in excel.py that will later run against a
live XlwingsBackend runs here in milliseconds, in CI, on any OS.

Layout mirrors test_files/Excella_Test_Workbook.xlsx:
  Row 1      header "Sales"
  Rows 2-13  12 sales values, totaling 138000
  Row 14     =SUM(E2:E13)
  Row 15     =AVERAGE(E2:E13)
"""

from excella.excel import inspect_sheet_data
from excella.fake_backend import FakeBackend


def build_sales_sheet():
    backend = FakeBackend()
    wb = backend.add_workbook("Excella_Test_Workbook.xlsx")
    sheet = wb.add_sheet("Sales_2026")

    sheet.seed_value("E1", "Sales")

    values = [10000, 12000, 9500, 11000, 13000, 10500,
              12500, 9800, 11500, 12200, 13500, 12500]
    assert sum(values) == 138000

    for offset, value in enumerate(values):
        sheet.seed_value(f"E{2 + offset}", value)

    sheet.seed_formula("E14", "=SUM(E2:E13)", value=138000)
    sheet.seed_formula("E15", "=AVERAGE(E2:E13)", value=11500)

    return backend, sheet


def test_inspect_sheet_finds_the_sales_column():
    _backend, sheet = build_sales_sheet()

    inspection = inspect_sheet_data(sheet)

    columns = {col.name: col for col in inspection.columns}
    assert "Sales" in columns

    sales = columns["Sales"]
    assert sales.letter == "E"
    assert sales.index == 5


def test_last_filled_row_lands_on_the_trailing_summary():
    # inspect_sheet_data doesn't know E14 is a summary vs. data - it
    # just reports the last non-empty cell in the column. Teasing
    # "where does the real data end" apart from "what's the last
    # filled cell" is exactly the job of the ChangeSet-based engine
    # we build next, not of inspection itself.
    _backend, sheet = build_sales_sheet()

    inspection = inspect_sheet_data(sheet)
    sales = next(c for c in inspection.columns if c.name == "Sales")

    assert sales.last_filled_row == 15
    assert sales.last_cell_formula == "=AVERAGE(E2:E13)"


def test_blank_header_column_is_skipped():
    _backend, sheet = build_sales_sheet()
    # A column with no header (e.g. a spacer column) must not show
    # up as a real column.
    sheet.seed_value("F1", "")
    sheet.seed_value("F2", 42)

    inspection = inspect_sheet_data(sheet)

    assert all(col.letter != "F" for col in inspection.columns)


def test_resolve_workbook_and_sheet_by_name():
    backend, _sheet = build_sales_sheet()

    wb = backend.resolve_workbook(pid=0, workbook_name="excella_test_workbook.xlsx")
    sheet = backend.resolve_sheet(wb, "sales_2026")

    assert sheet.name == "Sales_2026"
    assert sheet.workbook_name == "Excella_Test_Workbook.xlsx"
