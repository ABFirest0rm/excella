"""Unit tests: plan_lookup / execute_lookup request handling without Excel.

xlwings and the formula evaluator are replaced by small fakes, so these tests
cover validation, boundaries, stale-plan detection, reference qualification,
cross-instance rules and noncontiguous grouping. Real formula evaluation is
covered by tests/test_execute_lookup.py (marked ``excel``).
"""

from datetime import datetime

import pytest

import excella.tools.lookups as lookups
from excella.tools import cells
from excella.tools.lookups import execute_lookup, plan_lookup
from fakes import FakeApp, FakeBook, FakeSheet, FakeXlwings


PID = 4242
SALES_ID = f"{PID}:Sales.xlsx"

CATALOGUE = [
    ["Product ID", "Product Name", "Unit Price", "Category"],
    ["P101", "Laptop", 28000, "Computers"],
    ["P102", "Mouse", 500, "Accessories"],
    ["P103", "Keyboard", 1250, "Accessories"],
    ["P104", "Monitor", 12000, "Displays"],
    ["P105", 'USB "Pro" Hub', 1800, "Accessories"],
    ["P106", "Webcam", None, "Accessories"],
    ["P102", "Mouse revised", 650, "Accessories"],
]


class Evaluator:
    """Fake evaluate_formula: returns canned results, records calls."""

    def __init__(self, results=None, default=None):
        self.results = results or {}
        self.default = default or {"status": "success", "value": "ok", "data_type": "text"}
        self.calls = []

    def __call__(self, sheet, formula, *, allow_arrays=True):
        self.calls.append({"sheet": sheet.name, "formula": formula, "allow_arrays": allow_arrays})
        for fragment, result in self.results.items():
            if fragment in formula:
                return result
        return self.default


@pytest.fixture
def excel(monkeypatch):
    catalogue = FakeSheet("Product Catalogue", CATALOGUE)
    sales_sheet = FakeSheet("Sales", [["Order ID", "Product ID"], [1001, "P101"]])
    other = FakeSheet("Inputs", [["Key"], ["P101"]])

    sales = FakeBook("Sales.xlsx", [sales_sheet, catalogue])
    other_book = FakeBook("Other Book.xlsx", [other])

    monkeypatch.setattr(lookups, "xw", FakeXlwings([FakeApp(PID, [sales, other_book])]))

    evaluator = Evaluator()
    monkeypatch.setattr(lookups, "evaluate_formula", evaluator)

    return {"catalogue": catalogue, "evaluator": evaluator}


def plan_args(**changes):
    args = {
        "workbook_id": SALES_ID,
        "sheet_name": "Product Catalogue",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [3],
        "expected_return_headers": ["Unit Price"],
    }
    args.update(changes)
    return args


def make_plan(**changes):
    plan = plan_lookup.invoke(plan_args(**changes))
    assert plan["status"] == "ready", plan
    return plan


@pytest.mark.parametrize("changed", [False, True])
def test_append_revalidates_source_before_writing(excel, monkeypatch, changed):
    plan = make_plan()

    def fill(**kwargs):
        if changed:
            excel["catalogue"].values[(1, 3)] = "Renamed"
        problem = kwargs["revalidate"]()
        return problem if problem is not None else {"status": "success"}

    monkeypatch.setattr(lookups, "fill_column_range", fill)
    result = lookups.add_lookup_columns.invoke({
        "plan": plan, "destination_workbook_id": SALES_ID,
        "destination_sheet_name": "Sales", "key_column_index": 2,
        "expected_key_header": "Product ID",
    })
    assert result["status"] == ("header_mismatch" if changed else "success")


def test_append_stops_when_the_plan_changes_just_before_writing(excel, monkeypatch):
    from types import SimpleNamespace
    from unittest.mock import Mock

    writes = []

    class Range:
        """Records every attempt to change a cell."""

        address = "$C$1:$C$2"

        @property
        def api(self):
            return self

        def __setattr__(self, name, value):
            writes.append(name)

    # The second plan is still valid, but its formulas are different.
    prepare, plans = lookups.prepare_enrichment, []

    def changing(request):
        result = prepare(request)
        assert result["status"] == "ready"
        plans.append(result)
        return result if len(plans) == 1 else {**result, "formulas": ["=CHANGED"]}

    monkeypatch.setattr(lookups, "prepare_enrichment", changing)
    monkeypatch.setattr(cells, "inspect_range", lambda *args: {
        "status": "success", "address": Range.address, "shape": (2, 1),
        "start_column": 3, "end_column": 3, "end_row": 2, "cell_count": 2,
    })
    book = FakeBook("Sales.xlsx", [])
    book.sheets["Sales"] = SimpleNamespace(range=lambda *args: Range())
    monkeypatch.setattr(cells, "xw", FakeXlwings([FakeApp(PID, [book])]))
    change = Mock()
    monkeypatch.setattr(cells, "record_column_fill", Mock(return_value=change))

    result = lookups.add_lookup_columns.invoke({
        "plan": make_plan(), "destination_workbook_id": SALES_ID,
        "destination_sheet_name": "Sales", "key_column_index": 2,
        "expected_key_header": "Product ID",
    })

    assert result == {"status": "error", "reason": "stale_plan"}
    assert len(plans) == 2
    assert writes == []
    change.succeeded.assert_not_called()


def test_append_rejects_destination_changed_after_snapshot(monkeypatch):
    from types import SimpleNamespace
    from unittest.mock import Mock

    original = {"status": "success", "address": "$C$1:$C$2", "shape": (2, 1),
                "start_column": 3, "end_column": 3, "end_row": 2, "cell_count": 2}
    inspect = Mock(side_effect=[original, {"status": "error", "reason": "destination_occupied"}])
    monkeypatch.setattr(cells, "inspect_range", inspect)
    target = SimpleNamespace(address=original["address"])
    sheet = SimpleNamespace(range=Mock(return_value=target))
    book = FakeBook("Sales.xlsx", [])
    book.sheets["Sales"] = sheet
    monkeypatch.setattr(cells, "xw", FakeXlwings([FakeApp(PID, [book])]))
    change = Mock()
    monkeypatch.setattr(cells, "record_column_fill", Mock(return_value=change))

    result = cells.fill_column_range(SALES_ID, "Sales", 2, ["Price"], ["=1"])

    assert result["reason"] == "destination_changed"
    assert inspect.call_count == 2
    change.succeeded.assert_not_called()
    change.finish.assert_called_once()


def run(plan, **changes):
    args = {
        "plan": plan,
        "lookup_value": "P102",
        "execution_workbook_id": SALES_ID,
        "execution_sheet_name": "Product Catalogue",
    }
    args.update(changes)
    return execute_lookup.invoke(args)


# -- plan_lookup ----------------------------------------------------------------

@pytest.mark.parametrize(
    "changes, reason",
    [
        ({"return_column_indices": [], "expected_return_headers": []}, "no_return_columns"),
        (
            {"return_column_indices": [2, 3], "expected_return_headers": ["Product Name"]},
            "header_count_mismatch",
        ),
        ({"lookup_column_index": 0}, "invalid_column_index"),
        ({"return_column_indices": [16385]}, "invalid_column_index"),
        (
            {"return_column_indices": [2, 2], "expected_return_headers": ["A", "A"]},
            "duplicate_return_columns",
        ),
    ],
)
def test_plan_rejects_invalid_arguments(excel, changes, reason):
    result = plan_lookup.invoke(plan_args(**changes))
    assert result == {"status": "error", "reason": reason}


@pytest.mark.parametrize(
    "columns, headers",
    [
        ([2, 4], ["Product Name", "Category"]),
        ([4, 2], ["Category", "Product Name"]),
        ([2, 3, 4], ["Product Name", "Unit Price", "Category"]),
    ],
)
def test_plan_accepts_noncontiguous_and_reordered_columns(excel, columns, headers):
    plan = plan_lookup.invoke(plan_args(
        return_column_indices=columns, expected_return_headers=headers
    ))

    assert plan["status"] == "ready"
    assert plan["return_column_indices"] == columns  # order preserved
    assert plan["expected_return_headers"] == headers
    assert plan["start_row"] == 2
    assert plan["end_row"] == 8
    assert plan["return_last_rows"] == [8] * len(columns)


@pytest.mark.parametrize(
    "changes, column",
    [
        ({"expected_lookup_header": "Employee ID"}, 1),
        ({"expected_return_headers": ["Salary"]}, 3),
    ],
)
def test_plan_reports_header_mismatch(excel, changes, column):
    result = plan_lookup.invoke(plan_args(**changes))

    assert result["status"] == "header_mismatch"
    assert result["column_index"] == column


def test_plan_headers_match_case_and_whitespace_insensitively(excel):
    plan = plan_lookup.invoke(plan_args(expected_return_headers=["  unit price "]))
    assert plan["status"] == "ready"


def test_plan_boundaries(monkeypatch):
    sheet = FakeSheet("Data", [
        ["Product ID", "Unit Price"],
        ["P101", 28000],
        ["P102", 500],
        ["P103", None],
        ["P104", None],
    ])
    monkeypatch.setattr(lookups, "xw", FakeXlwings([FakeApp(PID, [FakeBook("B.xlsx", [sheet])])]))
    args = {
        "workbook_id": f"{PID}:B.xlsx",
        "sheet_name": "Data",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [2],
        "expected_return_headers": ["Unit Price"],
    }

    # Return column shorter than lookup column: fine.
    result = plan_lookup.invoke(args)
    assert (result["status"], result["end_row"], result["return_last_rows"]) == ("ready", 5, [3])

    # Return data beyond the lookup range: needs review.
    sheet.values[(7, 2)] = 9000
    result = plan_lookup.invoke(args)
    assert result["status"] == "needs_review"
    assert result["reason"] == "return_data_beyond_lookup_range"
    assert result["return_last_rows"] == [7]
    del sheet.values[(7, 2)]

    # Last lookup cell is a formula: needs review.
    sheet.formulas[(5, 1)] = '="P104"'
    result = plan_lookup.invoke(args)
    assert result["status"] == "needs_review"
    assert result["reason"] == "last_lookup_cell_is_formula"
    del sheet.formulas[(5, 1)]

    # No lookup data at all.
    for row in range(2, 6):
        sheet.values.pop((row, 1), None)
    result = plan_lookup.invoke(args)
    assert result == {"status": "error", "reason": "no_lookup_data"}


def test_plan_reports_missing_workbook(excel):
    result = plan_lookup.invoke(plan_args(workbook_id=f"{PID}:Missing.xlsx"))

    assert result["status"] == "error"
    assert result["reason"] == "excel_inspection_failed"


# -- execute_lookup -------------------------------------------------------------

def test_contiguous_lookup_uses_one_formula(excel):
    plan = make_plan(
        return_column_indices=[2, 3, 4],
        expected_return_headers=["Product Name", "Unit Price", "Category"],
    )
    excel["evaluator"].default = {
        "status": "success", "data_type": "array", "rows": 1, "columns": 3,
        "has_errors": False, "value": [["Mouse", 500.0, "Accessories"]],
    }

    result = run(plan)

    assert excel["evaluator"].calls == [{
        "sheet": "Product Catalogue",
        "formula": '=XLOOKUP("P102",$A$2:$A$8,$B$2:$D$8,,0,1)',
        "allow_arrays": True,
    }]
    assert result["formula"] == '=XLOOKUP("P102",$A$2:$A$8,$B$2:$D$8,,0,1)'
    assert result["return_array"] == "$B$2:$D$8"
    assert result["lookup_array"] == "$A$2:$A$8"
    assert [f["header"] for f in result["fields"]] == ["Product Name", "Unit Price", "Category"]


def test_noncontiguous_lookup_uses_one_formula_per_group(excel):
    plan = make_plan(return_column_indices=[2, 4], expected_return_headers=["Product Name", "Category"])
    excel["evaluator"].results = {
        "$B$2:$B$8": {"status": "success", "value": "Mouse", "data_type": "text"},
        "$D$2:$D$8": {"status": "success", "value": "Accessories", "data_type": "text"},
    }

    result = run(plan)

    assert [c["formula"] for c in excel["evaluator"].calls] == [
        '=XLOOKUP("P102",$A$2:$A$8,$B$2:$B$8,,0,1)',
        '=XLOOKUP("P102",$A$2:$A$8,$D$2:$D$8,,0,1)',
    ]
    assert all(c["allow_arrays"] is False for c in excel["evaluator"].calls)
    assert result["status"] == "success"
    assert result["value"] == [["Mouse", "Accessories"]]
    assert result["return_arrays"] == ["$B$2:$B$8", "$D$2:$D$8"]
    assert [(f["header"], f["value"]) for f in result["fields"]] == [
        ("Product Name", "Mouse"),
        ("Category", "Accessories"),
    ]


def test_reordered_columns_reported_in_requested_order(excel):
    plan = make_plan(return_column_indices=[4, 2], expected_return_headers=["Category", "Product Name"])
    excel["evaluator"].results = {
        "$B$2:$B$8": {"status": "success", "value": "Mouse", "data_type": "text"},
        "$D$2:$D$8": {"status": "success", "value": "Accessories", "data_type": "text"},
    }

    result = run(plan)

    assert [f["header"] for f in result["fields"]] == ["Category", "Product Name"]
    assert result["value"] == [["Accessories", "Mouse"]]


def test_fallback_and_modes_passed_to_every_group(excel):
    plan = make_plan(return_column_indices=[2, 4], expected_return_headers=["Product Name", "Category"])

    run(plan, lookup_value="P999", if_not_found=0, search_mode=-1)

    assert [c["formula"] for c in excel["evaluator"].calls] == [
        '=XLOOKUP("P999",$A$2:$A$8,$B$2:$B$8,0,0,-1)',
        '=XLOOKUP("P999",$A$2:$A$8,$D$2:$D$8,0,0,-1)',
    ]


def test_stale_plan_detected(excel):
    plan = make_plan()

    result = run({**plan, "end_row": 7})

    assert result["status"] == "error"
    assert result["reason"] == "stale_plan"
    assert result["current_plan"]["end_row"] == 8
    assert excel["evaluator"].calls == []


def test_header_change_after_planning_is_reported(excel):
    plan = make_plan()
    excel["catalogue"].values[(1, 3)] = "Cost"

    result = run(plan)

    assert result["status"] == "header_mismatch"
    assert result["column_index"] == 3
    assert excel["evaluator"].calls == []


def test_cross_sheet_execution_qualifies_references(excel):
    result = run(make_plan(), execution_sheet_name="Sales")

    assert result["lookup_array"] == "'Product Catalogue'!$A$2:$A$8"
    assert result["return_array"] == "'Product Catalogue'!$C$2:$C$8"
    assert excel["evaluator"].calls[0]["sheet"] == "Sales"


def test_cross_workbook_execution_qualifies_with_workbook(excel):
    result = run(
        make_plan(),
        execution_workbook_id=f"{PID}:Other Book.xlsx",
        execution_sheet_name="Inputs",
    )

    assert result["lookup_array"] == "'[Sales.xlsx]Product Catalogue'!$A$2:$A$8"
    assert result["execution_workbook_id"] == f"{PID}:Other Book.xlsx"


def test_cross_instance_execution_rejected(excel):
    result = run(make_plan(), execution_workbook_id=f"{PID + 1}:Sales.xlsx")

    assert result == {"status": "error", "reason": "cross_instance_lookup_not_supported"}


@pytest.mark.parametrize(
    "cell, expected_prefix, expected_key",
    [
        ({"sheet_name": "Product Catalogue", "row_index": 4, "column_index": 1}, "=XLOOKUP(A4,", "P103"),
        ({"sheet_name": "Sales", "row_index": 2, "column_index": 2}, "=XLOOKUP('Sales'!B2,", "P101"),
    ],
)
def test_lookup_cell_reference(excel, cell, expected_prefix, expected_key):
    result = run(make_plan(), lookup_value=None, lookup_cell={"workbook_id": SALES_ID, **cell})

    assert result["formula"].startswith(expected_prefix)
    assert result["lookup_value"] == expected_key


def test_lookup_key_is_reported_when_nothing_matches(excel):
    """The model must see the real key, not guess it, even for #N/A."""
    excel["evaluator"].default = {"status": "error", "reason": "excel_error", "excel_error": "#N/A"}

    result = run(make_plan(), lookup_value=None, lookup_cell={
        "workbook_id": SALES_ID, "sheet_name": "Sales", "row_index": 2, "column_index": 2,
    })

    assert result["reason"] == "excel_error"
    assert result["lookup_value"] == "P101"


def test_date_lookup_key_is_reported_as_text(excel):
    excel["catalogue"].values[(4, 1)] = datetime(2026, 12, 26)

    result = run(make_plan(), lookup_value=None, lookup_cell={
        "workbook_id": SALES_ID, "sheet_name": "Product Catalogue", "row_index": 4, "column_index": 1,
    })

    assert result["lookup_value"] == "2026-12-26T00:00:00"


def test_blank_lookup_cell_reports_no_key(excel):
    result = run(make_plan(), lookup_value=None, lookup_cell={
        "workbook_id": SALES_ID, "sheet_name": "Sales", "row_index": 9, "column_index": 2,
    })

    assert "lookup_value" not in result


def test_cross_workbook_lookup_cell_is_workbook_qualified(excel):
    result = run(make_plan(), lookup_value=None, lookup_cell={
        "workbook_id": f"{PID}:Other Book.xlsx",
        "sheet_name": "Inputs",
        "row_index": 2,
        "column_index": 1,
    })

    assert result["formula"].startswith("=XLOOKUP('[Other Book.xlsx]Inputs'!A2,")


@pytest.mark.parametrize(
    "changes",
    [
        {"lookup_value": None},
        {"lookup_cell": {"workbook_id": SALES_ID, "sheet_name": "Sales", "row_index": 2, "column_index": 1}},
    ],
)
def test_exactly_one_lookup_key_required(excel, changes):
    result = run(make_plan(), **changes)

    assert result == {"status": "error", "reason": "provide_exactly_one_lookup_key"}


def test_invalid_arguments_return_validation_message(excel):
    result = run(make_plan(), match_mode=99)

    assert isinstance(result, str)
    assert result.startswith("Invalid lookup arguments:")
