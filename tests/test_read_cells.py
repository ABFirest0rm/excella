"""The read-only cell tool, against temporary workbooks."""

import pytest

from excella.tools.reading import MAX_READ_CELLS, read_cells

pytestmark = pytest.mark.excel


@pytest.fixture
def book(new_workbook):
    book, book_id = new_workbook({"Data": []})
    book.wid = book_id
    return book


def read(book, address):
    return read_cells.invoke(
        {"workbook_id": book.wid, "sheet_name": "Data", "address": address}
    )


def test_reads_values_formulas_and_errors_without_changing_anything(book):
    sheet = book.sheets["Data"]
    sheet.range("A1").value = 42
    sheet.range("B1").formula = "=A1*2"
    sheet.range("C1").api.Value2 = "#N/A"
    sheet.range("D1").api.Value2 = "x" * 2000
    before = sheet.range("A1:E1").formula

    result = read(book, "A1:E1")

    assert result["status"] == "success"
    assert result["cells"][:3] == [
        {"address": "A1", "value": 42.0},
        {"address": "B1", "value": 84.0, "formula": "=A1*2"},
        {"address": "C1", "value": "#N/A"},
    ]
    assert len(result["cells"][3]["value"]) < 600
    assert len(result["cells"]) == 4  # E1 is empty
    assert sheet.range("A1:E1").formula == before


def test_single_empty_cell(book):
    assert read(book, "F2")["cells"] == []


@pytest.mark.parametrize(("address", "reason"), [
    (f"A1:A{MAX_READ_CELLS + 1}", "range_too_large"),
    ("A:A", "range_too_large"),
    ("A1,C1", "one_range_only"),
    ("not an address", "excel_read_failed"),
])
def test_refuses(book, address, reason):
    assert read(book, address)["reason"] == reason
