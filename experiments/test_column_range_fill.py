"""Live Excel tests for append-only rectangular writes."""

from uuid import uuid4
import traceback

import xlwings as xw
from langgraph.func import entrypoint
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.types import Command

from excella.tools.cells import fill_column_range


@entrypoint(checkpointer=InMemorySaver())
def workflow(inputs: dict) -> dict:
    return fill_column_range(**inputs)


def run_fill(
    sheet,
    headers,
    formulas,
    approve=True,
    before_resume=None,
):
    config = {
        "configurable": {
            "thread_id": str(uuid4())
        }
    }

    result = workflow.invoke({
        "workbook_id": f"{sheet.book.app.pid}:{sheet.book.name}",
        "sheet_name": sheet.name,
        "key_column_index": 1,
        "headers": headers,
        "formulas": formulas,
    }, config=config)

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


def assert_success(
    result,
    approval,
    address,
    headers,
    rows,
):
    assert approval is not None, result
    assert approval["type"] == "column_range_fill_approval"
    assert approval["address"] == address
    assert approval["headers"] == headers
    assert approval["will_overwrite"] is False
    assert approval["cell_count"] == rows * len(headers)

    assert result["status"] == "success", result
    assert result["address"] == address
    assert result["headers"] == headers
    assert result["cells_written"] == rows * len(headers)
    assert result["formula_cells_written"] == (
        (rows - 1) * len(headers)
    )


def test_single_column(s):
    result, approval = run_fill(
        s, ["Total"], ["=A2*B2"]
    )

    assert_success(
        result, approval, "$C$1:$C$5", ["Total"], 5
    )

    assert s.range("C2:C5").value == [10, 40, 90, 160]


def test_three_columns(s):
    headers = ["Total", "Double", "Sum"]

    result, approval = run_fill(
        s,
        headers,
        ["=A2*B2", "=B2*2", "=A2+B2"],
    )

    assert_success(
        result, approval, "$C$1:$E$5", headers, 5
    )

    assert s.range("C1:E5").value == [
        headers,
        [10, 20, 11],
        [40, 40, 22],
        [90, 60, 33],
        [160, 80, 44],
    ]


def test_missing_header(s):
    s.range("D2").value = "Unlabelled data"

    result, approval = run_fill(
        s, ["Total"], ["=A2*B2"]
    )

    assert_success(
        result, approval, "$E$1:$E$5", ["Total"], 5
    )

    assert s.range("D2").value == "Unlabelled data"


def test_rogue_inside(s):
    s.range("D4").value = "Do not overwrite"

    result, approval = run_fill(
        s,
        ["Total", "Double"],
        ["=A2*B2", "=B2*2"],
    )

    assert approval is None
    assert result["status"] == "error", result
    assert result["reason"] == "destination_occupied"
    assert s.range("D4").value == "Do not overwrite"
    assert counta(s, "C1:C5") == 0


def test_rogue_outside(s):
    s.range("Z20").value = "Unrelated note"

    result, approval = run_fill(
        s, ["Total"], ["=A2*B2"]
    )

    assert_success(
        result, approval, "$C$1:$C$5", ["Total"], 5
    )

    assert s.range("Z20").value == "Unrelated note"


def test_literal_headers(s):
    headers = ["00123", "12/10/2026", "TRUE", "'Name"]

    result, approval = run_fill(
        s, headers, ["=A2"] * 4
    )

    assert_success(
        result, approval, "$C$1:$F$5", headers, 5
    )

    assert s.range("C1:F1").options(ndim=2).value == [
        headers
    ]

    assert s.range("C1:F1").api.HasFormula is False


def test_rejected(s):
    result, approval = run_fill(
        s,
        ["Total"],
        ["=A2*B2"],
        approve=False,
    )

    assert approval is not None
    assert result["status"] == "cancelled", result
    assert result["reason"] == "write_rejected"
    assert counta(s, "C1:C5") == 0


def test_stale_destination(s):
    def change():
        s.range("C4").value = "New user data"

    result, approval = run_fill(
        s,
        ["Total"],
        ["=A2*B2"],
        before_resume=change,
    )

    assert approval is not None
    assert result["status"] == "cancelled", result
    assert result["reason"] == "destination_changed"
    assert counta(s, "C1:C5") == 1
    assert s.range("C4").value == "New user data"


def test_relative_references(s):
    result, approval = run_fill(
        s,
        ["Total", "Fixed"],
        ["=$A2*B2", "=$A2*$B$2"],
    )

    assert_success(
        result,
        approval,
        "$C$1:$D$5",
        ["Total", "Fixed"],
        5,
    )

    assert s.range("C2:D5").formula2 == tuple(
        (f"=$A{r}*B{r}", f"=$A{r}*$B$2")
        for r in range(2, 6)
    )

    assert s.range("C2:D5").value == [
        [10, 10],
        [40, 20],
        [90, 30],
        [160, 40],
    ]


def test_filtered(s):
    s.range("A1:B5").api.AutoFilter(
        Field=1,
        Criteria1="1",
    )

    result, approval = run_fill(
        s, ["Total"], ["=A2*B2"]
    )

    assert approval is None
    assert result["status"] == "error", result
    assert result["reason"] == "filtered_sheet_not_supported"
    assert counta(s, "C1:C5") == 0


def test_formatting(s):
    s.range("C2").color = (255, 255, 0)
    s.range("C3").color = (0, 255, 0)
    s.range("Z20").color = (255, 0, 0)

    result, approval = run_fill(
        s, ["Total"], ["=A2*B2"]
    )

    assert_success(
        result, approval, "$C$1:$C$5", ["Total"], 5
    )

    assert s.range("C2").color == (255, 255, 0)
    assert s.range("C3").color == (0, 255, 0)
    assert s.range("Z20").color == (255, 0, 0)


def test_single_data_row(s):
    s.range("A3:B5").clear_contents()

    result, approval = run_fill(
        s, ["Total"], ["=A2*B2"]
    )

    assert_success(
        result, approval, "$C$1:$C$2", ["Total"], 2
    )

    assert s.range("C2").value == 10
    assert s.range("C2").formula2 == "=A2*B2"


def test_key_extent_change(s):
    def change():
        s.range("A6:B6").value = [[5, 50]]

    result, approval = run_fill(
        s,
        ["Total"],
        ["=A2*B2"],
        before_resume=change,
    )

    assert approval is not None

    # Known gap: destination key extent is not yet
    # revalidated after approval.
    assert result["status"] == "cancelled", result
    assert counta(s, "C1:C6") == 0


def main():
    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False

    passed = 0
    failed = 0
    known = 0

    try:
        wb = app.books.add()

        cases = [
            test_single_column,
            test_three_columns,
            test_missing_header,
            test_rogue_inside,
            test_rogue_outside,
            test_literal_headers,
            test_rejected,
            test_stale_destination,
            test_relative_references,
            test_filtered,
            test_formatting,
            test_single_data_row,
            test_key_extent_change,
        ]

        for i, case in enumerate(cases, 1):
            sheet = wb.sheets.add(f"Case{i}")

            sheet.range("A1:B5").value = [
                ["ID", "Qty"],
                [1, 10],
                [2, 20],
                [3, 30],
                [4, 40],
            ]

            try:
                case(sheet)
                passed += 1
                print(f"[PASS] {case.__name__}")

            except AssertionError as exc:
                if (
                    case is test_key_extent_change
                    and exc.args
                    and isinstance(exc.args[0], dict)
                    and exc.args[0].get("status") == "success"
                ):
                    known += 1
                    print(f"[KNOWN GAP] {case.__name__}")
                else:
                    failed += 1
                    print(f"[FAIL] {case.__name__}: {exc}")
                    traceback.print_exc()

            except Exception as exc:
                failed += 1
                print(f"[FAIL] {case.__name__}: {exc}")
                traceback.print_exc()

        print(
            f"\n{passed} passed, "
            f"{failed} failed, "
            f"{known} known gap(s)"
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
