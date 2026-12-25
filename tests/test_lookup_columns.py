"""Live Excel tests: add_lookup_columns writes at once, into empty cells only."""

import pytest

from excella.tools.lookups import add_lookup_columns, plan_lookup
from fakes import last_tool_result, run_tool_in_agent_graph

pytestmark = pytest.mark.excel


@pytest.fixture
def setup(new_workbook):
    book, workbook_id = new_workbook({
        "Sales": [["Order", "Code"], [1, "P1"], [2, "P2"]],
        "Products": [["Code", "Name"], ["P1", "Pen"], ["P2", "Pad"]],
    })
    plan = plan_lookup.invoke({
        "workbook_id": workbook_id, "sheet_name": "Products",
        "lookup_column_index": 1, "expected_lookup_header": "Code",
        "return_column_indices": [2], "expected_return_headers": ["Name"],
    })
    return book, {
        "plan": plan, "destination_workbook_id": workbook_id,
        "destination_sheet_name": "Sales", "key_column_index": 2,
        "expected_key_header": "Code",
    }


def add(args, name):
    _, _, state = run_tool_in_agent_graph(
        add_lookup_columns, args, thread_id=f"lookup-{name}")
    assert "__interrupt__" not in state
    return last_tool_result(state)


def test_columns_are_written_without_asking(setup):
    book, args = setup

    assert add(args, "write")["status"] == "success"
    assert book.sheets["Sales"].range("C1:C3").value == ["Name", "Pen", "Pad"]
    assert book.sheets["Sales"].range("C2").formula.startswith("=XLOOKUP(")


# The plan was made before these edits.
@pytest.mark.parametrize("sheet, address, value, reason", [
    ("Products", "A4", ["P3", "Ink"], "stale_plan"),
    ("Products", "B1", "Title", "header_mismatch"),
    ("Sales", "B1", "SKU", "destination_header_mismatch"),
    ("Sales", "C3", "keep me", "destination_occupied"),
])
def test_problem_writes_nothing(setup, sheet, address, value, reason):
    book, args = setup
    book.sheets[sheet].range(address).value = value
    before = [str(s.used_range.formula) for s in book.sheets]

    result = add(args, reason)

    assert result.get("reason", result["status"]) == reason
    assert [str(s.used_range.formula) for s in book.sheets] == before
