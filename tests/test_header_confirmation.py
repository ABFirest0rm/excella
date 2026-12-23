"""A header renamed after approval ends the response with a question.

No Excel and no API: the live validation is stubbed, and the model is split
into its tool-bound and tool-less halves so each can be scripted.
"""

import io
import itertools

import pytest
from langchain_core.messages import HumanMessage, SystemMessage, ToolMessage
from langgraph.func import task
from langgraph.types import Command
from rich.console import Console

from excella import cli, ui
from excella.graph import build_graph
from excella.schemas import ExcelEnvironment
from excella.tools import cells, lookups
from excella.tools.columns import search_columns
from fakes import ScriptedChatModel, answer, multi_tool_call, tool_call, tool_results
from test_cancellation import ARGS, READY

_threads = itertools.count()

SOURCE_RENAMED = {
    "status": "header_mismatch", "sheet_name": "Products", "column_index": 1,
    "expected_header": "Code", "actual_header": "Prod",
}
DESTINATION_RENAMED = {
    "status": "error", "reason": "destination_header_mismatch",
    "sheet_name": "Sales", "column_index": 1,
    "expected_header": "Code", "actual_header": "SKU",
}
MISMATCHES = [
    (SOURCE_RENAMED, 'The header in Products column A was "Code" and now reads "Prod".'),
    (DESTINATION_RENAMED, 'The header in Sales column A was "Code" and now reads "SKU".'),
]


class SplitModel(ScriptedChatModel):
    """``self`` is the tool-less model; ``tools_bound`` the tool-calling one."""

    tools_bound: ScriptedChatModel

    def bind_tools(self, tools, **kwargs):
        return self.tools_bound


@pytest.fixture
def live(monkeypatch):
    state = {"result": READY}

    @task
    def inspect(workbook_id, sheet_name, key_column_index, output_columns):
        return {"status": "success", "address": "$D$1:$D$3", "cell_count": 3}

    monkeypatch.setattr(lookups, "prepare_enrichment", lambda request: state["result"])
    monkeypatch.setattr(cells, "inspect_range", inspect)
    monkeypatch.setattr(cells, "xw", None)  # nothing may be written

    return state


def build(bound, reply):
    model = SplitModel(script=reply, tools_bound=ScriptedChatModel(script=bound))
    graph = build_graph(model, [lookups.add_lookup_columns, search_columns],
                        environment_provider=lambda: ExcelEnvironment())
    config = {"configurable": {"thread_id": f"confirm-{next(_threads)}"}}
    return graph, config, model


def call():
    return tool_call("add_lookup_columns", **ARGS)


def ask(graph, config, text="add the column"):
    return graph.invoke({"messages": [HumanMessage(text)]}, config)


@pytest.mark.parametrize("mismatch, _", MISMATCHES)
def test_mismatch_is_answered_without_tools(live, mismatch, _):
    graph, config, model = build([call()], [answer("Is Prod right?")])
    ask(graph, config)

    live["result"] = mismatch
    state = graph.invoke(Command(resume=True), config)

    result = tool_results(state)[-1]
    assert result["needs_user_confirmation"] is True
    assert result["message"] == lookups.CONFIRM_MESSAGE
    assert "__interrupt__" not in state
    assert state["messages"][-1].content == "Is Prod right?"
    # The tool-less model was told why; the other one was not asked again.
    assert len(model.tools_bound.received) == 1
    system = model.received[-1][0]
    assert isinstance(system, SystemMessage) and "THIS REPLY ONLY" in system.content


@pytest.mark.parametrize("bad_reply", [
    answer("  "),
    tool_call("search_columns", column_name="Prod"),
])
@pytest.mark.parametrize("mismatch, sentence", MISMATCHES)
def test_the_question_is_asked_even_if_the_model_does_not(
    live, bad_reply, mismatch, sentence
):
    graph, config, _ = build([call()], [bad_reply])
    ask(graph, config)

    live["result"] = mismatch
    state = graph.invoke(Command(resume=True), config)

    last = state["messages"][-1]
    assert last.content.startswith(sentence)
    assert last.content.endswith("?")
    assert not last.tool_calls
    assert len(tool_results(state)) == 1


def test_later_calls_of_the_same_response_do_not_run(live):
    both = multi_tool_call(
        ("add_lookup_columns", ARGS),
        ("add_lookup_columns", ARGS),
        ("search_columns", {"column_name": "Prod"}),
    )
    graph, config, _ = build([both], [answer("Which column?")])
    ask(graph, config)

    live["result"] = SOURCE_RENAMED
    state = graph.invoke(Command(resume=True), config)

    assert "__interrupt__" not in state
    assert [r["reason"] for r in tool_results(state)[1:]] == [
        "skipped_until_user_confirms"
    ] * 2
    # Every requested call is answered, so the history stays valid.
    assert sum(isinstance(m, ToolMessage) for m in state["messages"]) == 3


def test_confirmed_retry_needs_fresh_approval(live):
    graph, config, _ = build(
        [call(), call(), answer("unused")], [answer("Is Prod right?"), answer("Which?")]
    )
    ask(graph, config)
    live["result"] = SOURCE_RENAMED
    graph.invoke(Command(resume=True), config)

    live["result"] = READY
    state = ask(graph, config, "yes, use Prod")

    assert "__interrupt__" in state  # tools are back, and so is the gate

    live["result"] = DESTINATION_RENAMED  # and live data is checked again
    state = graph.invoke(Command(resume=True), config)

    assert tool_results(state)[-1]["needs_user_confirmation"] is True
    assert state["messages"][-1].content == "Which?"


@pytest.mark.parametrize("problem", [
    {"status": "error", "reason": "stale_plan"},
    {"status": "error", "reason": "excel_inspection_failed"},
])
def test_other_changes_keep_their_tools(live, problem):
    graph, config, _ = build([call(), answer("done")], [])
    ask(graph, config)

    live["result"] = problem
    state = graph.invoke(Command(resume=True), config)

    assert "needs_user_confirmation" not in tool_results(state)[-1]
    assert state["messages"][-1].content == "done"


def test_mismatch_before_approval_is_not_held(live):
    live["result"] = SOURCE_RENAMED
    graph, config, _ = build([call(), answer("replanned")], [])

    state = ask(graph, config)

    assert state["messages"][-1].content == "replanned"


@pytest.fixture
def screen(monkeypatch):
    buffer = io.StringIO()
    monkeypatch.setattr(ui, "console", Console(
        file=buffer, theme=ui.THEME, width=120, color_system=None,
        markup=False, emoji=False, highlight=False,
    ))
    return buffer


@pytest.mark.parametrize("mismatch, sentence", MISMATCHES)
def test_cli_shows_sources_then_warns_with_both_headers(
    live, screen, monkeypatch, mismatch, sentence
):
    graph, config, _ = build([call()], [answer("Is that right?")])
    prompts = []

    def approve(_):
        prompts.append(screen.getvalue())
        live["result"] = mismatch
        return "y"

    monkeypatch.setattr("builtins.input", approve)
    cli.run_turn(graph, {"messages": [HumanMessage("add it")]}, config, None)
    output = screen.getvalue()

    assert len(prompts) == 1
    for line in (
        "Key column:  Code (Sales, column A)",
        "Matched to:  Code (Products, column A)",
        "Returns:     Name (Products, column B)",
    ):
        assert line in prompts[0]
    assert f"! The approved change was not applied. {sentence}" in output
    assert output.index("not applied") < output.index("Is that right?")


@pytest.mark.parametrize("actual", [None, ""])
def test_emptied_header_is_described(actual):
    text = lookups.describe_header_change({**SOURCE_RENAMED, "actual_header": actual})

    assert text.endswith('was "Code" and is now empty.')
