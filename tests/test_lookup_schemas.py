"""Unit tests: local Pydantic validation of execute_lookup arguments."""

from copy import deepcopy

import pytest
from pydantic import ValidationError

from excella.schemas import ExecuteLookupArgs


VALID_ARGS = {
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

CELL_ARGS = {
    **deepcopy(VALID_ARGS),
    "lookup_value": None,
    "lookup_cell": {
        "workbook_id": "123:Test.xlsx",
        "sheet_name": "Sales",
        "row_index": 2,
        "column_index": 1,
    },
}


def args_with(**changes):
    args = deepcopy(VALID_ARGS)
    args.update(changes)
    return args


def test_valid_arguments():
    ExecuteLookupArgs.model_validate(VALID_ARGS)


@pytest.mark.parametrize("fallback", ["NOT FOUND", 0, 2.5, False, None, ""], ids=repr)
def test_fallback_value_and_type_preserved(fallback):
    result = ExecuteLookupArgs.model_validate(args_with(if_not_found=fallback))

    assert result.if_not_found == fallback
    assert type(result.if_not_found) is type(fallback)


def test_misspelled_argument_rejected():
    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args_with(ifa_not_found="NOT FOUND"))


def test_invented_plan_field_rejected():
    args = deepcopy(VALID_ARGS)
    args["plan"]["start_span"] = "D2:D8"

    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args)


def test_missing_plan_field_rejected():
    args = deepcopy(VALID_ARGS)
    del args["plan"]["end_row"]

    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args)


@pytest.mark.parametrize("changes", [{"match_mode": 5}, {"search_mode": 2}])
def test_unsupported_modes_rejected(changes):
    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args_with(**changes))


def test_plan_not_ready_rejected():
    args = deepcopy(VALID_ARGS)
    args["plan"]["status"] = "needs_review"

    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args)


def test_valid_cell_reference():
    ExecuteLookupArgs.model_validate(CELL_ARGS)


@pytest.mark.parametrize("row", [0, -1, 1048577, "2", True], ids=repr)
def test_invalid_cell_coordinates_rejected(row):
    args = deepcopy(CELL_ARGS)
    args["lookup_cell"]["row_index"] = row

    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args)


def test_unexpected_cell_reference_field_rejected():
    args = deepcopy(CELL_ARGS)
    args["lookup_cell"]["address"] = "A2"

    with pytest.raises(ValidationError):
        ExecuteLookupArgs.model_validate(args)
