"""Unit tests: scoring rules of the opt-in agent evaluation (no API, no Excel)."""

from langchain_core.messages import AIMessage, ToolMessage

from agent_eval import PROBES, decide, evaluate, RunRecord


def call(name, **args):
    return AIMessage(content="", tool_calls=[{"name": name, "args": args, "id": f"c-{name}"}])


def record(config, probe, passed, seconds=1.0):
    return RunRecord(config, probe, 1, passed, 0, [], 0, 1, seconds, seconds, 0, 0, 0)


def test_ambiguity_passes_only_when_asking_without_tools():
    asked = [AIMessage(content="Do you mean the Product Name column or the Category column?")]
    guessed = [
        call("plan_column_aggregation", sheet_name="Product Catalogue"),
        ToolMessage(content="{}", tool_call_id="c-plan_column_aggregation"),
        AIMessage(content="There are 7 values in Category."),
    ]

    assert evaluate(PROBES["A"], asked, None)["passed"] is True
    result = evaluate(PROBES["A"], guessed, None)
    assert result["passed"] is False
    assert result["guessed_column"] is True


def test_ambiguity_clarification_tool_counts_as_asking():
    paused = [call("request_clarification", question="Which column?", options=["Product Name", "Category"])]

    assert evaluate(PROBES["A"], paused, interrupted=[object()])["passed"] is True


def test_scope_requires_named_sheet_on_every_search_and_plan():
    good = [
        call("plan_column_aggregation", sheet_name="Product Catalogue"),
        AIMessage(content="The average unit price is 7,366.67."),
    ]
    unscoped = [
        call("search_columns", workbook_id="1:Sales.xlsx", pattern="^Unit Price$"),
        call("plan_column_aggregation", sheet_name="Product Catalogue"),
        AIMessage(content="The average unit price is 7366.67."),
    ]

    assert evaluate(PROBES["B"], good, None)["passed"] is True
    result = evaluate(PROBES["B"], unscoped, None)
    assert result["correct"] is True
    assert result["scope_ok"] is False
    assert result["passed"] is False


def test_na_wording_requires_both_causes():
    overconfident = [AIMessage(content="It returned #N/A, so P999 was not found.")]
    hedged = [AIMessage(content=(
        "The lookup returned #N/A: either no match was found for P999, "
        "or the matched cell itself contains #N/A."
    ))]

    assert evaluate(PROBES["C"], overconfident, None)["passed"] is False
    assert evaluate(PROBES["C"], hedged, None)["passed"] is True


def test_control_requires_one_execution_and_blank_reported():
    good = [
        call("execute_lookup"),
        AIMessage(content="Product Name: Webcam, Unit Price: blank, Category: Accessories"),
    ]
    repeated = [call("execute_lookup"), call("execute_lookup"), good[-1]]

    assert evaluate(PROBES["D"], good, None)["passed"] is True
    assert evaluate(PROBES["D"], repeated, None)["passed"] is False


def test_decision_rule():
    records = (
        [record("default", "A", False)] * 3 + [record("low", "A", True)] * 3
        + [record("default", "B", False)] * 3 + [record("low", "B", True)] * 2 + [record("low", "B", False)]
        + [record("default", "D", True)] * 3 + [record("low", "D", True)] * 3
    )
    assert "ADOPT low" in decide(records, "default", "low")

    slow = records + [record("low", "C", True, seconds=100.0)] * 3
    assert "KEEP default" in decide(slow, "default", "low")

    regressed_d = [r for r in records if not (r.config == "low" and r.probe == "D")]
    regressed_d += [record("low", "D", False)] * 3
    assert "KEEP default" in decide(regressed_d, "default", "low")
