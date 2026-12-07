from copy import deepcopy

from pydantic import ValidationError

from excella.schemas import ExecuteLookupArgs


valid_args = {
    "plan": {
        "workbook_id": "123:Test.xlsx",
        "workbook_name": "Test.xlsx",
        "sheet_name": "Product Catalogue",
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [3],
        "expected_return_headers": ["Unit Price"],
        "start_row": 2,
        "end_row": 8,
        "return_last_rows": [8],
        "status": "ready",
    },
    "execution_workbook_id": "123:Test.xlsx",
    "execution_sheet_name": "Product Catalogue",
    "lookup_value": "P101",
}


def expect_valid(name, args):
    result = ExecuteLookupArgs.model_validate(args)
    print(f"PASS: {name}")
    return result


def expect_invalid(name, args):
    try:
        ExecuteLookupArgs.model_validate(args)
    except ValidationError:
        print(f"PASS: {name} rejected")
    else:
        raise AssertionError(f"FAIL: {name} was accepted")


# 1. Valid arguments
expect_valid("Valid lookup", valid_args)


# 2. Preserve fallback types
for fallback in ["NOT FOUND", 0, 2.5, False, None, ""]:
    args = deepcopy(valid_args)
    args["if_not_found"] = fallback

    result = expect_valid(
        f"Fallback {fallback!r}", args
    )

    assert result.if_not_found == fallback
    assert type(result.if_not_found) is type(fallback)


# 3. Misspelled argument
args = deepcopy(valid_args)
args["ifa_not_found"] = "NOT FOUND"
expect_invalid("Misspelled fallback parameter", args)


# 4. Invented plan field
args = deepcopy(valid_args)
args["plan"]["start_span"] = "D2:D8"
expect_invalid("Invented plan field", args)


# 5. Missing required plan field
args = deepcopy(valid_args)
del args["plan"]["end_row"]
expect_invalid("Missing plan field", args)


# 6. Unsupported modes
args = deepcopy(valid_args)
args["match_mode"] = 5
expect_invalid("Invalid match mode", args)

args = deepcopy(valid_args)
args["search_mode"] = 2
expect_invalid("Unsupported search mode", args)


# 7. Plan not ready
args = deepcopy(valid_args)
args["plan"]["status"] = "needs_review"
expect_invalid("Plan not ready", args)


# 8. Valid cell reference
args = deepcopy(valid_args)
args["lookup_value"] = None

args["lookup_cell"] = {
    "workbook_id": "123:Test.xlsx",
    "sheet_name": "Sales",
    "row_index": 2,
    "column_index": 1,
}

expect_valid("Valid cell reference", args)


# 9. Invalid coordinates
for row in [0, -1, 1048577, "2", True]:
    bad_args = deepcopy(args)
    bad_args["lookup_cell"]["row_index"] = row
    expect_invalid(f"Invalid row {row!r}", bad_args)


# 10. Unexpected cell reference field
bad_args = deepcopy(args)
bad_args["lookup_cell"]["address"] = "A2"
expect_invalid("Unexpected cell reference field", bad_args)


print("\nAll lookup schema tests passed!")
