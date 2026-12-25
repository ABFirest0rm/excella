"""Regression tests for the Gemini-facing tool schemas.

Pydantic validation and the schema Gemini actually receives are different
things: langchain-google-genai collapses a nullable multi-type union
(e.g. ``str | int | float | bool | None``) to its last non-null member,
so ``if_not_found`` was declared to Gemini as a nullable BOOLEAN.

These tests run the installed adapter offline (no network, no API key,
no Excel calls) and assert on the declarations it produces.

Run either way:
    uv run pytest tests/test_gemini_tool_schema.py -v
    uv run python -m tests.test_gemini_tool_schema
"""

from importlib.metadata import version

import pytest
from langchain_core.tools import StructuredTool
from langchain_google_genai._function_utils import (
    convert_to_genai_function_declarations,
)

from excella.schemas import ExecuteLookupArgs
from excella.tools.aggregations import plan_column_aggregation
from excella.tools.calculations import execute_calculation
from excella.tools.cells import write_cell
from excella.tools.columns import search_columns
from excella.tools.lookups import execute_lookup, plan_lookup, add_lookup_columns
from excella.tools.charts import create_chart
from excella.tools.reading import read_cells

# Same list as excella.graph.tools. Not imported from graph.py because
# importing it constructs the Gemini client and loads .env.
TOOLS = [
    search_columns,
    read_cells,
    plan_column_aggregation,
    write_cell,
    execute_calculation,
    plan_lookup,
    execute_lookup,
    add_lookup_columns,
    create_chart,
]

VERSIONS = (
    f"langchain-google-genai {version('langchain-google-genai')}, "
    f"google-genai {version('google-genai')}, "
    f"langchain-core {version('langchain-core')}, "
    f"pydantic {version('pydantic')}"
)

SCALAR_TYPES = {"STRING", "INTEGER", "NUMBER", "BOOLEAN"}


def gemini_properties(tool) -> dict:
    """Return the parameter properties exactly as the adapter declares them."""

    [genai_tool] = convert_to_genai_function_declarations([tool])
    [declaration] = genai_tool.function_declarations
    return declaration.model_dump(exclude_none=True, mode="json")["parameters"]


# ---------------------------------------------------------------------------
# Provider-facing schema
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("field", ["lookup_value", "if_not_found"])
def test_execute_lookup_scalar_unions_are_not_collapsed(field):
    parameters = gemini_properties(execute_lookup)
    prop = parameters["properties"][field]

    assert "type" not in prop, (
        f"{field} collapsed to a single type {prop.get('type')!r} ({VERSIONS})"
    )
    assert "any_of" in prop, f"{field} has no any_of: {prop} ({VERSIONS})"

    declared = {option["type"] for option in prop["any_of"]}
    assert declared == SCALAR_TYPES, f"{field}: {declared} ({VERSIONS})"

    assert field not in parameters.get("required", []), (
        f"{field} must stay optional ({VERSIONS})"
    )


def test_execute_lookup_other_fields_unchanged():
    parameters = gemini_properties(execute_lookup)
    props = parameters["properties"]

    assert props["lookup_cell"]["type"] == "OBJECT"
    assert props["lookup_cell"]["nullable"] is True
    assert set(props["lookup_cell"]["required"]) == {
        "workbook_id", "sheet_name", "row_index", "column_index",
    }

    assert props["match_mode"]["type"] == "INTEGER"
    assert props["search_mode"]["type"] == "INTEGER"
    assert props["plan"]["type"] == "OBJECT"

    assert set(parameters["required"]) == {
        "plan", "execution_workbook_id", "execution_sheet_name",
    }


@pytest.mark.parametrize("tool", TOOLS, ids=lambda t: t.name)
def test_no_registered_tool_collapses_a_multi_type_union(tool):
    """Generic guard for current and future tools.

    Any argument whose JSON schema allows two or more non-null types must
    reach Gemini as any_of with the same number of options.
    """

    json_props = tool.tool_call_schema.model_json_schema().get("properties", {})
    gemini_props = gemini_properties(tool).get("properties", {})

    for name, schema in json_props.items():
        options = schema.get("anyOf", [])
        non_null = [o for o in options if o.get("type") != "null"]

        if len(non_null) < 2:
            continue

        declared = gemini_props[name]
        assert len(declared.get("any_of", [])) == len(non_null), (
            f"{tool.name}.{name}: union of {len(non_null)} types was declared "
            f"to Gemini as {declared} ({VERSIONS}). "
            "Use SkipJsonSchema[None] instead of a nullable union."
        )


# ---------------------------------------------------------------------------
# Local validation keeps literal types
# ---------------------------------------------------------------------------

def _echo_types(**kwargs) -> dict:
    return {
        "lookup_value": (kwargs["lookup_value"], type(kwargs["lookup_value"])),
        "if_not_found": (kwargs["if_not_found"], type(kwargs["if_not_found"])),
    }


# Stub with the real args_schema, so values pass through LangChain's own
# argument parsing exactly as they would for execute_lookup, but without
# touching Excel.
ECHO_TOOL = StructuredTool.from_function(
    func=_echo_types,
    name="execute_lookup_echo",
    description="Type echo for tests.",
    args_schema=ExecuteLookupArgs,
)

BASE_ARGS = {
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
}

PRESERVED = [
    ("P101", str),
    ("", str),
    ("0", str),
    ("TRUE", str),
    (0, int),
    (1, int),
    (-5, int),
    (1.5, float),
    (2.0, float),
    (False, bool),
    (True, bool),
    (None, type(None)),
]


@pytest.mark.parametrize("field", ["lookup_value", "if_not_found"])
@pytest.mark.parametrize("value, expected_type", PRESERVED, ids=repr)
def test_literal_value_and_type_preserved(field, value, expected_type):
    other = "if_not_found" if field == "lookup_value" else "lookup_value"
    args = {**BASE_ARGS, field: value, other: "P101"}

    result_value, result_type = ECHO_TOOL.invoke(args)[field]

    assert result_type is expected_type, (field, value, result_type)
    assert result_value == value


@pytest.mark.parametrize("field", ["lookup_value", "if_not_found"])
def test_omitted_value_defaults_to_none(field):
    other = "if_not_found" if field == "lookup_value" else "lookup_value"
    result_value, result_type = ECHO_TOOL.invoke({**BASE_ARGS, other: "P101"})[field]

    assert result_value is None and result_type is type(None)


@pytest.mark.parametrize("field", ["lookup_value", "if_not_found"])
@pytest.mark.parametrize("bad", [[1], {"a": 1}], ids=repr)
def test_non_scalar_values_rejected(field, bad):
    with pytest.raises(Exception):
        ExecuteLookupArgs.model_validate({**BASE_ARGS, field: bad})

def _required_by_path(gemini: dict, pydantic: dict, defs: dict, path: str = "") -> list:
    """Pair Gemini's and Pydantic's ``required`` lists for every object
    in a tool's parameters, including nested objects and array items."""

    while "$ref" in pydantic:
        pydantic = defs[pydantic["$ref"].split("/")[-1]]

    # Optional fields are anyOf [schema, null] in Pydantic's schema.
    if "anyOf" in pydantic and "any_of" not in gemini:
        branches = [b for b in pydantic["anyOf"] if b.get("type") != "null"]
        if len(branches) == 1:
            return _required_by_path(gemini, branches[0], defs, path)

    pairs = []

    if "properties" in gemini and "properties" in pydantic:
        pairs.append((
            path or "<root>",
            sorted(gemini.get("required", [])),
            sorted(pydantic.get("required", [])),
        ))

        for name, child in gemini["properties"].items():
            if name in pydantic["properties"]:
                pairs += _required_by_path(
                    child, pydantic["properties"][name], defs, f"{path}.{name}"
                )

    if "items" in gemini and "items" in pydantic:
        pairs += _required_by_path(
            gemini["items"], pydantic["items"], defs, f"{path}[]"
        )

    return pairs


@pytest.mark.parametrize("tool", TOOLS, ids=lambda t: t.name)
def test_gemini_required_fields_match_pydantic(tool):
    # langchain-google-genai marked every field of a nested model as
    # required (seen with the old create_chart(plan=...) schema), which
    # told Gemini to send optional fields such as new_sheet_name.
    pydantic = tool.tool_call_schema.model_json_schema()
    defs = pydantic.get("$defs", {})

    pairs = _required_by_path(gemini_properties(tool), pydantic, defs)

    assert pairs, f"{tool.name}: no object schemas compared"

    for path, declared, expected in pairs:
        assert declared == expected, (
            f"{tool.name}{path}: Gemini requires {declared}, "
            f"Pydantic requires {expected} ({VERSIONS})"
        )


def test_chart_tool_schema_is_flat():
    parameters = gemini_properties(create_chart)
    props = parameters["properties"]

    assert set(props["chart_type"]["enum"]) == {
        "column", "bar", "line", "pie"
    }
    assert set(props["destination"]["enum"]) == {"same_sheet", "new_sheet"}
    assert props["series_column_indices"]["type"] == "ARRAY"

    # The model supplies planning arguments only: no computed plan.
    assert "plan" not in props
    assert all(prop.get("type") != "OBJECT" for prop in props.values())

    assert set(parameters["required"]) == {
        "workbook_id",
        "sheet_name",
        "chart_type",
        "category_column_index",
        "expected_category_header",
        "series_column_indices",
        "expected_series_headers",
    }

    # Optional fields carry real descriptions, not adapter placeholders.
    for field in ("new_sheet_name", "title"):
        description = props[field]["description"]
        assert "Optional" in description
        assert "{" not in description


if __name__ == "__main__":
    raise SystemExit(pytest.main([__file__, "-v"]))
