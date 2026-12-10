"""Live XLOOKUP enrichment tests using an isolated Excel workbook."""

from uuid import uuid4
import traceback

import xlwings as xw
from langgraph.func import entrypoint
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.types import Command

from excella.tools.lookups import (
    plan_lookup,
    add_lookup_columns,
)


@entrypoint(checkpointer=InMemorySaver())
def workflow(inputs: dict) -> dict:
    return add_lookup_columns.invoke(inputs)


def workbook_id(sheet):
    return f"{sheet.book.app.pid}:{sheet.book.name}"


def make_plan(source, indices, headers):
    plan = plan_lookup.invoke({
        "workbook_id": workbook_id(source),
        "sheet_name": source.name,
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": indices,
        "expected_return_headers": headers,
    })

    assert plan["status"] == "ready", plan
    return plan


def run_enrichment(
    source,
    destination,
    indices,
    source_headers,
    approve=True,
    before_resume=None,
    **kwargs,
):
    plan = make_plan(
        source, indices, source_headers
    )

    inputs = {
        "plan": plan,
        "destination_workbook_id": workbook_id(destination),
        "destination_sheet_name": destination.name,
        "key_column_index": 1,
        "expected_key_header": "Product ID",
        **kwargs,
    }

    config = {
        "configurable": {
            "thread_id": str(uuid4()),
        }
    }

    result = workflow.invoke(
        inputs, config=config
    )

    approval = None

    if "__interrupt__" in result:
        approval = result["__interrupt__"][0].value

        if before_resume is not None:
            before_resume()

        result = workflow.invoke(
            Command(resume=approve),
            config=config,
        )

    return result, approval


def counta(sheet, address):
    return sheet.book.app.api.WorksheetFunction.CountA(
        sheet.range(address).api
    )


def assert_success(result, approval, headers):
    assert approval is not None, result
    assert result["status"] == "success", result
    assert result["headers"] == headers
    assert result["columns_added"] == len(headers)
    assert approval["headers"] == headers
    assert approval["will_overwrite"] is False


def test_single_column(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [3], ["Price"],
        if_not_found=0,
    )

    assert_success(result, approval, ["Price"])

    assert dest.range("C1:C5").value == [
        "Price", 500, 28000, 0, 1250
    ]


def test_multiple_columns(source, dest):
    headers = ["Name", "Price", "Category"]

    result, approval = run_enrichment(
        source, dest,
        [2, 3, 4], headers,
        if_not_found="Missing",
    )

    assert_success(result, approval, headers)

    assert result["address"] == "$C$1:$E$5"
    assert result["formula_cells_written"] == 12

    assert dest.range("C1:E5").value == [
        headers,
        ["Mouse", 500, "Accessories"],
        ["Laptop", 28000, "Computers"],
        ["Missing", "Missing", "Missing"],
        ["Keyboard", 1250, "Accessories"],
    ]


def test_noncontiguous_columns(source, dest):
    headers = ["Name", "Category"]

    result, approval = run_enrichment(
        source, dest,
        [2, 4], headers,
        if_not_found="Missing",
    )

    assert_success(result, approval, headers)

    assert dest.range("C1:D5").value == [
        headers,
        ["Mouse", "Accessories"],
        ["Laptop", "Computers"],
        ["Missing", "Missing"],
        ["Keyboard", "Accessories"],
    ]


def test_reordered_columns(source, dest):
    headers = ["Category", "Price", "Name"]

    result, approval = run_enrichment(
        source, dest,
        [4, 3, 2], headers,
        if_not_found="Missing",
    )

    assert_success(result, approval, headers)

    assert dest.range("C1:E5").value == [
        headers,
        ["Accessories", 500, "Mouse"],
        ["Computers", 28000, "Laptop"],
        ["Missing", "Missing", "Missing"],
        ["Accessories", 1250, "Keyboard"],
    ]


def test_custom_headers(source, dest):
    headers = ["Product Name", "Unit Cost"]

    result, approval = run_enrichment(
        source, dest,
        [2, 3], ["Name", "Price"],
        headers=headers,
        if_not_found=0,
    )

    assert_success(result, approval, headers)
    assert dest.range("C1:D1").value == headers


def test_invalid_header_count(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [2, 3], ["Name", "Price"],
        headers=["Product Name"],
    )

    assert approval is None
    assert result["status"] == "error", result
    assert result["reason"] == "header_count_mismatch"
    assert counta(dest, "C1:D5") == 0


def test_boolean_fallback(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [3], ["Price"],
        if_not_found=False,
    )

    assert_success(result, approval, ["Price"])
    assert dest.range("C4").value is False


def test_default_fallback(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [3], ["Price"],
    )

    assert_success(result, approval, ["Price"])

    assert dest.api.Evaluate(
        "ISNA(C4)"
    )


def test_formula_references(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [3], ["Price"],
        if_not_found=0,
    )

    assert_success(result, approval, ["Price"])

    expected = tuple(
        (
            f"=XLOOKUP($A{row},"
            f"'Product Catalogue'!$A$2:$A$4,"
            f"'Product Catalogue'!$C$2:$C$4,"
            f"0,0,1)",
        )
        for row in range(2, 6)
    )

    assert dest.range("C2:C5").formula2 == expected


def test_approval_rejected(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [2, 3], ["Name", "Price"],
        approve=False,
    )

    assert approval is not None
    assert result["status"] == "cancelled", result
    assert result["reason"] == "write_rejected"
    assert counta(dest, "C1:D5") == 0


def test_destination_changed(source, dest):
    def change():
        dest.range("D4").value = "User data"

    result, approval = run_enrichment(
        source, dest,
        [2, 3], ["Name", "Price"],
        before_resume=change,
    )

    assert approval is not None
    assert result["status"] == "cancelled", result
    assert result["reason"] == "destination_changed"
    assert dest.range("D4").value == "User data"
    assert counta(dest, "C1:D5") == 1


def test_live_recalculation(source, dest):
    result, approval = run_enrichment(
        source, dest,
        [3], ["Price"],
        if_not_found=0,
    )

    assert_success(result, approval, ["Price"])
    assert dest.range("C2").value == 500

    # Change the source price after enrichment.
    source.range("C3").value = 750

    dest.book.app.calculate()

    # Written formulas should recalculate.
    assert dest.range("C2").value == 750


def main():
    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False

    passed = 0
    failed = 0

    try:
        wb = app.books.add()

        source = wb.sheets.add("Product Catalogue")

        cases = [
            test_single_column,
            test_multiple_columns,
            test_noncontiguous_columns,
            test_reordered_columns,
            test_custom_headers,
            test_invalid_header_count,
            test_boolean_fallback,
            test_default_fallback,
            test_formula_references,
            test_approval_rejected,
            test_destination_changed,
            test_live_recalculation,
        ]

        for i, case in enumerate(cases, 1):

            # Reset source for each test.
            source.range("A1:D4").value = [
                ["Product ID", "Name", "Price", "Category"],
                ["P101", "Laptop", 28000, "Computers"],
                ["P102", "Mouse", 500, "Accessories"],
                ["P103", "Keyboard", 1250, "Accessories"],
            ]

            dest = wb.sheets.add(f"Orders_{i}")

            dest.range("A1:B5").value = [
                ["Product ID", "Quantity"],
                ["P102", 2],
                ["P101", 1],
                ["P999", 3],
                ["P103", 4],
            ]

            try:
                case(source, dest)
                passed += 1
                print(f"[PASS] {case.__name__}")

            except Exception as exc:
                failed += 1
                print(f"[FAIL] {case.__name__}: {exc}")
                traceback.print_exc()

        print(
            f"\n{passed} passed, "
            f"{failed} failed"
        )

    finally:
        try:
            for book in list(app.books):
                book.close()
        finally:
            app.quit()

    return int(failed > 0)


if __name__ == "__main__":
    raise SystemExit(main())
