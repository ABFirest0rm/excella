"""Live Excel tests: execute_lookup against real workbooks.

Converted from a 49-case script that needed Excella_Lookup_Sales.xlsx and
Excella_Lookup_HR.xlsx open and added temporary books to the user's Excel.
Every original case is preserved (the original section and number are in
each test name or docstring); all workbooks are now temporary and live in a
separate hidden Excel instance. New cases cover noncontiguous and reordered
columns, labelled fields, blanks, fallbacks and partial errors.
"""

import pytest

from excella.tools.lookups import execute_lookup, plan_lookup


pytestmark = pytest.mark.excel


def assert_validation_error(result):
    assert isinstance(result, str), result
    assert result.startswith("Invalid lookup arguments:"), result


def ready_plan(**args):
    plan = plan_lookup.invoke(args)
    assert plan["status"] == "ready", plan
    return plan


@pytest.fixture
def sales_id(lookup_workbooks):
    return lookup_workbooks["sales_id"]


@pytest.fixture
def plan(sales_id):
    return ready_plan(
        workbook_id=sales_id,
        sheet_name="Product Catalogue",
        lookup_column_index=1,
        expected_lookup_header="Product ID",
        return_column_indices=[3],
        expected_return_headers=["Unit Price"],
    )


@pytest.fixture
def multi_plan(sales_id):
    return ready_plan(
        workbook_id=sales_id,
        sheet_name="Product Catalogue",
        lookup_column_index=1,
        expected_lookup_header="Product ID",
        return_column_indices=[2, 3, 4],
        expected_return_headers=["Product Name", "Unit Price", "Category"],
    )


@pytest.fixture
def base_args(plan, sales_id):
    return {
        "plan": plan,
        "lookup_value": "P101",
        "execution_workbook_id": sales_id,
        "execution_sheet_name": "Product Catalogue",
    }


def run(base_args, **changes):
    return execute_lookup.invoke({**base_args, **changes})


# =============================================================================
# Initial tests (original cases 1-8)
# =============================================================================

def test_01_same_sheet_literal_lookup(base_args):
    result = run(base_args)

    assert result["status"] == "success", result
    assert result["data_type"] == "number"
    assert result["value"] == 28000.0
    assert result["lookup_array"] == "$A$2:$A$8"
    assert result["return_array"] == "$C$2:$C$8"
    assert result["formula"] == '=XLOOKUP("P101",$A$2:$A$8,$C$2:$C$8,,0,1)'
    assert result["fields"] == [{
        "header": "Unit Price", "column_index": 3, "column": "C",
        "value": 28000.0, "data_type": "number",
    }]


def test_02_cross_sheet_lookup(base_args):
    result = run(base_args, execution_sheet_name="Sales")

    assert result["status"] == "success", result
    assert result["value"] == 28000.0
    assert result["lookup_array"] == "'Product Catalogue'!$A$2:$A$8"
    assert result["return_array"] == "'Product Catalogue'!$C$2:$C$8"


def test_03_multiple_return_columns(base_args, multi_plan):
    result = run(base_args, plan=multi_plan)

    assert result["status"] == "success", result
    assert result["data_type"] == "array"
    assert (result["rows"], result["columns"]) == (1, 3)
    assert result["has_errors"] is False
    assert result["value"] == [["Laptop", 28000.0, "Computers"]]


def test_04_missing_lookup_key(base_args):
    result = run(base_args, lookup_value="P999")

    assert result["status"] == "error", result
    assert result["excel_error"] == "#N/A"


def test_05_custom_fallback(base_args):
    result = run(base_args, lookup_value="P999", if_not_found="Not Found")

    assert result["status"] == "success", result
    assert result["value"] == "Not Found"


def test_06_lookup_returning_blank(base_args):
    result = run(base_args, lookup_value="P106")

    assert result["status"] == "success", result
    assert result["data_type"] == "blank"
    assert result["value"] is None
    assert result["fields"][0]["data_type"] == "blank"


def test_07_plan_not_ready(base_args, plan):
    assert_validation_error(run(base_args, plan={**plan, "status": "needs_review"}))


def test_08_stale_plan(base_args, plan):
    result = run(base_args, plan={**plan, "end_row": 7})

    assert result["status"] == "error", result
    assert result["reason"] == "stale_plan"
    assert result["current_plan"]["end_row"] == 8


# =============================================================================
# Extended execution tests (original section 2, cases 1-11)
# =============================================================================

@pytest.fixture
def hr_args(lookup_workbooks, sales_id):
    hr_plan = ready_plan(
        workbook_id=lookup_workbooks["hr_id"],
        sheet_name="Employee's Master",
        lookup_column_index=2,
        expected_lookup_header="Employee ID",
        return_column_indices=[1],
        expected_return_headers=["Employee Name"],
    )
    return {
        "plan": hr_plan,
        "lookup_value": 201,
        "execution_workbook_id": sales_id,
        "execution_sheet_name": "Sales",
    }


def test_ext01_cross_workbook_numeric_lookup(hr_args):
    result = execute_lookup.invoke(hr_args)

    assert result["status"] == "success", result
    assert result["value"] == "Anita Rao"
    assert result["lookup_array"] == "'[Excella_Lookup_HR.xlsx]Employee''s Master'!$B$2:$B$7"
    assert result["return_array"] == "'[Excella_Lookup_HR.xlsx]Employee''s Master'!$A$2:$A$7"


def test_ext02_numeric_and_text_keys_remain_distinct(hr_args):
    result = execute_lookup.invoke({**hr_args, "lookup_value": "201"})

    assert result["status"] == "success", result
    assert result["value"] == "Text ID employee"


def test_ext03_multi_column_lookup_containing_blank(base_args, multi_plan):
    result = run(base_args, plan=multi_plan, lookup_value="P106")

    assert result["status"] == "success", result
    assert result["data_type"] == "array"
    assert result["has_errors"] is False
    assert (result["rows"], result["columns"]) == (1, 3)
    assert result["value"] == [["Webcam", None, "Accessories"]]
    # New: labelled fields make the blank explicit.
    assert [(f["header"], f["value"], f["data_type"]) for f in result["fields"]] == [
        ("Product Name", "Webcam", "text"),
        ("Unit Price", None, "blank"),
        ("Category", "Accessories", "text"),
    ]


def test_ext04_multi_column_missing_key(base_args, multi_plan):
    result = run(base_args, plan=multi_plan, lookup_value="P999")

    assert result["status"] == "error", result
    assert result["excel_error"] == "#N/A"


def test_ext05_multi_column_scalar_fallback(base_args, multi_plan):
    result = run(base_args, plan=multi_plan, lookup_value="P999", if_not_found="Not Found")

    assert result["status"] == "success", result
    assert result["value"] == "Not Found"
    assert [f["value"] for f in result["fields"]] == ["Not Found"] * 3


@pytest.mark.parametrize("fallback, expected_type", [(0, "number"), (False, "boolean"), ("", "text")])
def test_ext06_fallback_literal_types(base_args, fallback, expected_type):
    result = run(base_args, lookup_value="P999", if_not_found=fallback)

    assert result["status"] == "success", result
    assert result["value"] == fallback
    assert result["data_type"] == expected_type


def test_ext07_duplicate_keys_first_match(base_args):
    result = run(base_args, lookup_value="P102")

    assert result["status"] == "success", result
    assert result["value"] == 500.0


def test_ext08_invalid_execution_worksheet(base_args):
    result = run(base_args, execution_sheet_name="Nonexistent_Sheet")

    assert result["status"] == "error", result
    assert result["reason"] == "lookup_execution_failed"


def test_ext09_cross_instance_execution_rejected(base_args, lookup_workbooks):
    pid = lookup_workbooks["app"].pid
    result = run(base_args, execution_workbook_id=f"{pid + 1}:Excella_Lookup_Sales.xlsx")

    assert result["status"] == "error", result
    assert result["reason"] == "cross_instance_lookup_not_supported"


def test_ext10_malformed_plan_rejected(base_args):
    assert_validation_error(run(base_args, plan={"status": "ready"}))


def test_ext11_invalid_execution_workbook(base_args, lookup_workbooks):
    pid = lookup_workbooks["app"].pid
    result = run(base_args, execution_workbook_id=f"{pid}:Nonexistent_Workbook.xlsx")

    assert result["status"] == "error", result
    assert result["reason"] == "lookup_execution_failed"


# =============================================================================
# Live mutation tests (original cases 12-20)
# =============================================================================

MUTABLE_ROWS = [
    ["Product ID", "Name", "Price", "Category"],
    ["P101", "Laptop", 28000, "Computers"],
    ["P102", "Mouse", 500, "Accessories"],
    ["P103", "Keyboard", 1250, "Accessories"],
]


@pytest.fixture
def mutable(new_workbook):
    book, workbook_id = new_workbook({"Data": MUTABLE_ROWS})
    sheet = book.sheets["Data"]
    plan_args = {
        "workbook_id": workbook_id,
        "sheet_name": "Data",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [3],
        "expected_return_headers": ["Price"],
    }
    args = {
        "plan": ready_plan(**plan_args),
        "lookup_value": "P101",
        "execution_workbook_id": workbook_id,
        "execution_sheet_name": "Data",
    }
    return {"book": book, "sheet": sheet, "plan_args": plan_args, "args": args}


def test_12_live_value_change(mutable):
    mutable["sheet"].range("C2").value = 30000

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "success", result
    assert result["value"] == 30000.0


def test_13_live_lookup_header_change(mutable):
    mutable["sheet"].range("A1").value = "Item ID"

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "header_mismatch", result
    assert result["column_index"] == 1


def test_14_live_return_header_change(mutable):
    mutable["sheet"].range("C1").value = "Cost"

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "header_mismatch", result
    assert result["column_index"] == 3


def test_15_live_data_expansion(mutable):
    mutable["sheet"].range("A5:D5").value = [["P104", "Monitor", 12000, "Displays"]]

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "error", result
    assert result["reason"] == "stale_plan"
    assert result["current_plan"]["end_row"] == 5


def test_16_live_data_contraction(mutable):
    mutable["sheet"].range("A4:D4").clear_contents()

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "error", result
    assert result["reason"] == "stale_plan"
    assert result["current_plan"]["end_row"] == 3


def test_17_live_suspicious_boundary(mutable):
    mutable["sheet"].range("C6").value = 5000

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "needs_review", result
    assert result["reason"] == "return_data_beyond_lookup_range"


def test_18_source_excel_error_propagation(mutable):
    mutable["sheet"].range("C2").formula = "=1/0"

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "error", result
    assert result["reason"] == "excel_error"
    assert result["excel_error"] == "#DIV/0!"


def test_19_multi_column_lookup_containing_error(mutable):
    mutable["sheet"].range("C2").formula = "=1/0"
    multi = ready_plan(**{
        **mutable["plan_args"],
        "return_column_indices": [2, 3, 4],
        "expected_return_headers": ["Name", "Price", "Category"],
    })

    result = execute_lookup.invoke({**mutable["args"], "plan": multi})

    assert result["status"] == "success", result
    assert result["data_type"] == "array"
    assert result["has_errors"] is True
    assert (result["rows"], result["columns"]) == (1, 3)
    assert result["value"][0][0] == "Laptop"
    assert result["value"][0][2] == "Computers"
    assert len(result["cell_errors"]) == 1
    error = result["cell_errors"][0]
    assert (error["row_offset"], error["column_offset"]) == (0, 1)
    assert error["excel_error"] == "#DIV/0!"
    assert result["fields"][1]["data_type"] == "error"


def test_20_source_workbook_closed_after_planning(mutable):
    mutable["book"].close()

    result = execute_lookup.invoke(mutable["args"])

    assert result["status"] == "error", result
    assert result["reason"] == "excel_inspection_failed"


# =============================================================================
# Lookup option tests (original section 3, cases 1-8 => overall 31-49)
# =============================================================================

OPTION_ROWS = [
    ["Key", "Value"],
    [10, "Ten"],
    [20, "Twenty"],
    [30, "Thirty"],
    [30, "Thirty revised"],
    [40, "Forty"],
]


@pytest.fixture
def options(new_workbook):
    book, workbook_id = new_workbook({"Lookup Data": OPTION_ROWS, "Inputs": [["Key"], [30]]})
    plan = ready_plan(
        workbook_id=workbook_id,
        sheet_name="Lookup Data",
        lookup_column_index=1,
        expected_lookup_header="Key",
        return_column_indices=[2],
        expected_return_headers=["Value"],
    )
    return {
        "book": book,
        "workbook_id": workbook_id,
        "args": {
            "plan": plan,
            "execution_workbook_id": workbook_id,
            "execution_sheet_name": "Lookup Data",
        },
        "same_sheet_cell": {
            "workbook_id": workbook_id, "sheet_name": "Lookup Data", "row_index": 4, "column_index": 1,
        },
        "cross_sheet_cell": {
            "workbook_id": workbook_id, "sheet_name": "Inputs", "row_index": 2, "column_index": 1,
        },
    }


def test_opt01_same_sheet_cell_reference(options):
    result = execute_lookup.invoke({**options["args"], "lookup_cell": options["same_sheet_cell"]})

    assert result["status"] == "success", result
    assert result["value"] == "Thirty"
    assert result["formula"].startswith("=XLOOKUP(A4,")


def test_opt02_cross_sheet_cell_reference(options):
    result = execute_lookup.invoke({**options["args"], "lookup_cell": options["cross_sheet_cell"]})

    assert result["status"] == "success", result
    assert result["value"] == "Thirty"
    assert result["formula"].startswith("=XLOOKUP('Inputs'!A2,")


def test_opt03_live_lookup_cell_change(options):
    options["book"].sheets["Inputs"].range("A2").value = 40

    result = execute_lookup.invoke({**options["args"], "lookup_cell": options["cross_sheet_cell"]})

    assert result["status"] == "success", result
    assert result["value"] == "Forty"
    assert result["lookup_value"] == 40


def test_opt04_cross_workbook_cell_reference(options, new_workbook):
    key_book, key_id = new_workbook({"Keys": [["Key"], [20]]})

    result = execute_lookup.invoke({
        **options["args"],
        "lookup_cell": {"workbook_id": key_id, "sheet_name": "Keys", "row_index": 2, "column_index": 1},
    })

    assert result["status"] == "success", result
    assert result["value"] == "Twenty"
    assert result["lookup_value"] == 20
    assert result["formula"].startswith(f"=XLOOKUP('[{key_book.name}]Keys'!A2,")


@pytest.mark.parametrize(
    "name, value, match, search, expected",
    [
        ("Exact match", 20, 0, 1, "Twenty"),
        ("Next smaller", 25, -1, 1, "Twenty"),
        ("Next larger", 25, 1, 1, "Thirty"),
        ("First duplicate", 30, 0, 1, "Thirty"),
        ("Last duplicate", 30, 0, -1, "Thirty revised"),
    ],
)
def test_opt05_match_and_search_modes(options, name, value, match, search, expected):
    result = execute_lookup.invoke({
        **options["args"],
        "lookup_value": value,
        "match_mode": match,
        "search_mode": search,
    })

    assert result["status"] == "success", (name, result)
    assert result["value"] == expected, name


SCHEMA_REJECTED = {
    "invalid_lookup_cell_coordinates",
    "invalid_lookup_cell",
    "invalid_match_mode",
    "unsupported_search_mode",
}


@pytest.mark.parametrize(
    "name, overrides, expected_reason",
    [
        ("Neither lookup key supplied", lambda o: {}, "provide_exactly_one_lookup_key"),
        (
            "Both lookup keys supplied",
            lambda o: {"lookup_value": 30, "lookup_cell": o["same_sheet_cell"]},
            "provide_exactly_one_lookup_key",
        ),
        (
            "Invalid cell coordinates",
            lambda o: {"lookup_cell": {**o["same_sheet_cell"], "row_index": 0}},
            "invalid_lookup_cell_coordinates",
        ),
        ("Incomplete cell reference", lambda o: {"lookup_cell": {"row_index": 2}}, "invalid_lookup_cell"),
        ("Invalid match mode", lambda o: {"lookup_value": 30, "match_mode": 99}, "invalid_match_mode"),
        (
            "Ascending binary search blocked",
            lambda o: {"lookup_value": 30, "search_mode": 2},
            "unsupported_search_mode",
        ),
        (
            "Descending binary search blocked",
            lambda o: {"lookup_value": 30, "search_mode": -2},
            "unsupported_search_mode",
        ),
        (
            "Cross-instance lookup cell",
            lambda o: {"lookup_cell": {
                **o["same_sheet_cell"],
                "workbook_id": f"{int(o['workbook_id'].split(':')[0]) + 1}:{o['book'].name}",
            }},
            "cross_instance_lookup_not_supported",
        ),
    ],
)
def test_opt06_invalid_arguments(options, name, overrides, expected_reason):
    result = execute_lookup.invoke({**options["args"], **overrides(options)})

    if expected_reason in SCHEMA_REJECTED:
        assert_validation_error(result)
    else:
        assert result["status"] == "error", (name, result)
        assert result["reason"] == expected_reason, name


def test_opt07_wildcard_matching(options):
    options["book"].sheets["Lookup Data"].range("A2:A6").value = [
        ["Apple"], ["Banana"], ["Apricot"], ["Orange"], ["Grape"],
    ]

    result = execute_lookup.invoke({**options["args"], "lookup_value": "Ap*", "match_mode": 2})

    assert result["status"] == "success", result
    assert result["value"] == "Ten"


def test_opt08_cell_like_text_remains_literal(options):
    options["book"].sheets["Lookup Data"].range("A2").value = "A4"

    result = execute_lookup.invoke({**options["args"], "lookup_value": "A4"})

    assert result["status"] == "success", result
    assert result["value"] == "Ten"
    assert result["formula"].startswith('=XLOOKUP("A4",')


# =============================================================================
# New: noncontiguous, reordered, blank, fallback and partial-error lookups
# =============================================================================

def catalogue_plan(sales_id, columns, headers):
    return ready_plan(
        workbook_id=sales_id,
        sheet_name="Product Catalogue",
        lookup_column_index=1,
        expected_lookup_header="Product ID",
        return_column_indices=columns,
        expected_return_headers=headers,
    )


def labelled(result):
    return [(f["header"], f["column"], f["value"], f["data_type"]) for f in result["fields"]]


def test_new_noncontiguous_columns(base_args, sales_id):
    plan = catalogue_plan(sales_id, [2, 4], ["Product Name", "Category"])

    result = run(base_args, plan=plan, lookup_value="P102")

    assert result["status"] == "success", result
    assert result["formulas"] == [
        '=XLOOKUP("P102",$A$2:$A$8,$B$2:$B$8,,0,1)',
        '=XLOOKUP("P102",$A$2:$A$8,$D$2:$D$8,,0,1)',
    ]
    assert result["value"] == [["Mouse", "Accessories"]]
    assert labelled(result) == [
        ("Product Name", "B", "Mouse", "text"),
        ("Category", "D", "Accessories", "text"),
    ]


def test_new_reordered_columns(base_args, sales_id):
    plan = catalogue_plan(sales_id, [4, 2], ["Category", "Product Name"])

    result = run(base_args, plan=plan, lookup_value="P102")

    assert labelled(result) == [
        ("Category", "D", "Accessories", "text"),
        ("Product Name", "B", "Mouse", "text"),
    ]


def test_new_noncontiguous_with_blank(base_args, sales_id):
    plan = catalogue_plan(sales_id, [4, 2, 3], ["Category", "Product Name", "Unit Price"])

    result = run(base_args, plan=plan, lookup_value="P106")

    assert result["status"] == "success", result
    assert len(result["formulas"]) == 2  # [4] and [2, 3]
    assert labelled(result) == [
        ("Category", "D", "Accessories", "text"),
        ("Product Name", "B", "Webcam", "text"),
        ("Unit Price", "C", None, "blank"),
    ]


def test_new_noncontiguous_missing_key_reported_once(base_args, sales_id):
    plan = catalogue_plan(sales_id, [2, 4], ["Product Name", "Category"])

    result = run(base_args, plan=plan, lookup_value="P999")

    assert result["status"] == "error", result
    assert result["excel_error"] == "#N/A"
    assert len(result["formulas"]) == 2
    assert "fields" not in result


@pytest.mark.parametrize("fallback, data_type", [("Not Found", "text"), (0, "number"), (False, "boolean")])
def test_new_noncontiguous_fallback(base_args, sales_id, fallback, data_type):
    plan = catalogue_plan(sales_id, [2, 4], ["Product Name", "Category"])

    result = run(base_args, plan=plan, lookup_value="P999", if_not_found=fallback)

    assert result["status"] == "success", result
    assert [(f["value"], f["data_type"]) for f in result["fields"]] == [(fallback, data_type)] * 2


def test_new_noncontiguous_partial_error(mutable):
    mutable["sheet"].range("C2").formula = "=1/0"
    plan = ready_plan(**{
        **mutable["plan_args"],
        "return_column_indices": [4, 3],
        "expected_return_headers": ["Category", "Price"],
    })

    result = execute_lookup.invoke({**mutable["args"], "plan": plan})

    assert result["status"] == "success", result
    assert result["has_errors"] is True
    assert result["fields"][0] == {
        "header": "Category", "column_index": 4, "column": "D",
        "value": "Computers", "data_type": "text",
    }
    assert result["fields"][1]["data_type"] == "error"
    assert result["fields"][1]["excel_error"] == "#DIV/0!"
    assert result["cell_errors"][0]["column_offset"] == 1


def test_new_noncontiguous_cross_sheet(base_args, sales_id):
    plan = catalogue_plan(sales_id, [2, 4], ["Product Name", "Category"])

    result = run(base_args, plan=plan, execution_sheet_name="Sales")

    assert result["return_arrays"] == [
        "'Product Catalogue'!$B$2:$B$8",
        "'Product Catalogue'!$D$2:$D$8",
    ]
    assert result["value"] == [["Laptop", "Computers"]]


def test_new_duplicate_columns_rejected(sales_id):
    result = plan_lookup.invoke({
        "workbook_id": sales_id,
        "sheet_name": "Product Catalogue",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [2, 2],
        "expected_return_headers": ["Product Name", "Product Name"],
    })

    assert result == {"status": "error", "reason": "duplicate_return_columns"}
