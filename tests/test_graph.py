"""Unit tests: agent graph routing, step budget and recovery.

Uses a scripted chat model and stub tools, so no Excel, API key or network
is needed. (The interactive runner that used to live here is now
``excella.cli``: ``uv run python -m excella.cli``.)
"""

import importlib

import pytest
from langchain_core.messages import AIMessage, HumanMessage, SystemMessage, ToolMessage
from langchain_core.tools import tool
from langgraph.types import Command, interrupt

import excella.graph as graph_module
from excella.graph import (
    DEFAULT_RECURSION_LIMIT,
    STEP_LIMIT_MESSAGE,
    TOOLS,
    build_graph,
    build_llm,
)
from excella.schemas import ExcelEnvironment, SheetInfo, WorkbookInfo
from fakes import ScriptedChatModel, answer, multi_tool_call, tool_call, tool_results


ENVIRONMENT = ExcelEnvironment(
    active_workbook_id="1:Book.xlsx",
    workbooks=[
        WorkbookInfo(
            id="1:Book.xlsx",
            name="Book.xlsx",
            sheets=[SheetInfo(name="Data")],
            active_sheet="Data",
        )
    ],
)

calls: list[dict] = []

# Real side effects of gated_write, in the order they happened.
effects: list[str] = []


@tool
def ping(text: str = "x") -> dict:
    """Stub tool that records its calls."""
    calls.append({"text": text})
    return {"status": "success", "echo": text}


@tool
def ask_approval(cell: str) -> dict:
    """Stub tool that pauses for human approval, like write_cell."""
    decision = interrupt({"type": "overwrite_approval", "cell": cell})
    return {"status": "success" if decision is True else "cancelled"}


@tool
def gated_write(name: str) -> dict:
    """Stub approval-gated write, like write_cell, that records each
    real side effect. ``seen`` is what earlier writes had already done
    when this call planned, like a chart choosing a free location."""
    seen = list(effects)
    decision = interrupt({"type": "write_approval", "name": name, "seen": seen})

    if decision is not True:
        return {"status": "cancelled", "name": name}

    effects.append(name)
    return {"status": "success", "name": name, "seen": seen}


@pytest.fixture(autouse=True)
def reset_calls():
    calls.clear()
    effects.clear()


def make_graph(model, tools=(ping,), **kwargs):
    return build_graph(
        model,
        list(tools),
        environment_provider=lambda: ENVIRONMENT,
        **kwargs,
    )


def config(thread: str) -> dict:
    return {"configurable": {"thread_id": thread}}


def assert_history_valid(messages):
    """Every tool call has a matching tool result (Gemini requires this)."""
    requested = {c["id"] for m in messages if isinstance(m, AIMessage) for c in m.tool_calls}
    answered = {m.tool_call_id for m in messages if isinstance(m, ToolMessage)}
    assert requested == answered


# -- construction -------------------------------------------------------------

def test_import_does_not_build_model_or_graph():
    module = importlib.reload(graph_module)
    assert module.get_graph.cache_info().currsize == 0


def test_default_tool_registry():
    assert [t.name for t in TOOLS] == [
        "search_columns",
        "read_cells",
        "plan_column_aggregation",
        "write_cell",
        "execute_calculation",
        "plan_lookup",
        "execute_lookup",
        "add_lookup_columns",
        "create_chart",
    ]

def test_unknown_module_attribute_raises():
    with pytest.raises(AttributeError):
        graph_module.not_a_real_attribute  # noqa: B018


def test_build_llm_reads_configuration(monkeypatch):
    monkeypatch.setenv("GOOGLE_API_KEY", "dummy-key-for-offline-test")
    monkeypatch.setenv("EXCELLA_MODEL", "gemini-test-model")
    monkeypatch.setenv("EXCELLA_THINKING_LEVEL", "low")
    monkeypatch.setenv("EXCELLA_LLM_TIMEOUT", "15")
    monkeypatch.setenv("EXCELLA_LLM_MAX_RETRIES", "1")
    monkeypatch.setattr(graph_module, "load_dotenv", lambda: None)

    llm = build_llm()

    assert llm.model.endswith("gemini-test-model")
    assert llm.reasoning_effort == "low"
    assert llm.timeout == 15
    assert llm.max_retries == 1


def test_build_llm_defaults(monkeypatch):
    monkeypatch.setenv("GOOGLE_API_KEY", "dummy-key-for-offline-test")
    for name in (
        "EXCELLA_MODEL",
        "EXCELLA_THINKING_LEVEL",
        "EXCELLA_LLM_TIMEOUT",
        "EXCELLA_LLM_MAX_RETRIES",
    ):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setattr(graph_module, "load_dotenv", lambda: None)

    llm = build_llm()

    assert llm.model.endswith(graph_module.DEFAULT_MODEL)
    assert llm.reasoning_effort is None  # model's own default
    assert llm.timeout == graph_module.DEFAULT_LLM_TIMEOUT_SECONDS
    assert llm.max_retries == graph_module.DEFAULT_LLM_MAX_RETRIES


# -- routing ------------------------------------------------------------------

def test_plain_answer_ends_turn_and_prompt_includes_environment():
    model = ScriptedChatModel(script=[answer("Hello")])
    out = make_graph(model).invoke({"messages": [HumanMessage("hi")]}, config("plain"))

    assert out["messages"][-1].content == "Hello"
    system = model.received[0][0]
    assert isinstance(system, SystemMessage)
    assert "Book.xlsx (ID: 1:Book.xlsx) [ACTIVE WORKBOOK]" in system.content
    assert calls == []


def test_tool_call_routes_through_tool_node_and_back():
    model = ScriptedChatModel(script=[tool_call("ping", text="abc"), answer("done")])
    out = make_graph(model).invoke({"messages": [HumanMessage("go")]}, config("route"))

    assert calls == [{"text": "abc"}]
    kinds = [type(m).__name__ for m in out["messages"]]
    assert kinds == ["HumanMessage", "AIMessage", "ToolMessage", "AIMessage"]
    assert '"echo": "abc"' in out["messages"][2].content
    # The model saw the tool result on its second call.
    assert isinstance(model.received[1][-1], ToolMessage)


# -- step budget --------------------------------------------------------------

def looping_model():
    return ScriptedChatModel(fallback=lambda messages: tool_call("ping"))


def test_default_recursion_limit_is_practical():
    assert DEFAULT_RECURSION_LIMIT == 30
    graph = make_graph(looping_model())
    assert graph.config["recursion_limit"] == 30


@pytest.mark.parametrize("limit, expected_tool_calls", [(4, 1), (10, 4), (30, 14)])
def test_budget_stops_cleanly_without_recursion_error(limit, expected_tool_calls):
    graph = make_graph(looping_model(), recursion_limit=limit)

    out = graph.invoke({"messages": [HumanMessage("loop")]}, config(f"budget-{limit}"))

    assert len(calls) == expected_tool_calls
    last = out["messages"][-1]
    assert isinstance(last, AIMessage)
    assert last.content == STEP_LIMIT_MESSAGE
    assert not last.tool_calls
    assert_history_valid(out["messages"])


def test_conversation_recovers_after_budget_exhaustion():
    model = looping_model()
    graph = make_graph(model, recursion_limit=10)
    cfg = config("recover")

    graph.invoke({"messages": [HumanMessage("loop")]}, cfg)

    # Next turn: the model answers normally, and the budget resets per turn.
    model.fallback = None
    model.script = [tool_call("ping", text="second"), answer("All good")]
    out = graph.invoke({"messages": [HumanMessage("try again")]}, cfg)

    assert out["messages"][-1].content == "All good"
    assert calls[-1] == {"text": "second"}
    assert_history_valid(out["messages"])

    # The history the model received was valid too.
    assert_history_valid(model.received[-1])


def test_multistep_request_within_budget_is_not_cut_short():
    script = [tool_call("ping", text=str(i)) for i in range(8)] + [answer("finished")]
    model = ScriptedChatModel(script=script)

    out = make_graph(model).invoke({"messages": [HumanMessage("go")]}, config("multi"))

    assert len(calls) == 8
    assert out["messages"][-1].content == "finished"


# -- human-in-the-loop plumbing -------------------------------------------------

@pytest.mark.parametrize("approved, status", [(True, "success"), (False, "cancelled")])
def test_tool_interrupt_pauses_and_resumes_inside_agent_graph(approved, status):
    model = ScriptedChatModel(script=[tool_call("ask_approval", cell="E14"), answer("ok")])
    graph = make_graph(model, tools=(ask_approval,))
    cfg = config(f"approval-{approved}")

    paused = graph.invoke({"messages": [HumanMessage("overwrite E14")]}, cfg)
    assert paused["__interrupt__"][0].value == {"type": "overwrite_approval", "cell": "E14"}
    assert graph.get_state(cfg).next == ("tools",)

    resumed = graph.invoke(Command(resume=approved), cfg)

    tool_message = next(m for m in resumed["messages"] if isinstance(m, ToolMessage))
    assert f'"status": "{status}"' in tool_message.content
    assert resumed["messages"][-1].content == "ok"
    assert_history_valid(resumed["messages"])


# -- several tool calls in one model message -------------------------------------

@pytest.mark.parametrize(
    "decisions",
    [(True, True), (True, False), (False, True), (False, False)],
)
def test_each_gated_call_gets_its_own_decision_and_runs_once(decisions):
    # Gemini may request several writes in one message. LangGraph re-runs a
    # whole graph step on resume, so the calls must run one per step: each
    # approval then belongs to one call, and an approved write is never
    # repeated when a later call pauses.
    model = ScriptedChatModel(script=[
        multi_tool_call(
            ("gated_write", {"name": "A"}),
            ("ping", {"text": "between"}),
            ("gated_write", {"name": "B"}),
        ),
        answer("done"),
    ])
    graph = make_graph(model, tools=(ping, gated_write))
    cfg = config(f"multi-approval-{decisions}")

    state = graph.invoke({"messages": [HumanMessage("two writes")]}, cfg)
    shown = []

    for decision in decisions:
        assert len(state["__interrupt__"]) == 1
        request = state["__interrupt__"][0].value
        shown.append(request["name"])

        # The second call plans only after the first has finished.
        if request["name"] == "B":
            assert request["seen"] == (["A"] if decisions[0] else [])

        state = graph.invoke(Command(resume=decision), cfg)

    assert "__interrupt__" not in state
    assert shown == ["A", "B"]

    # Exactly the approved writes happened, once each, in order.
    assert effects == [name for name, ok in zip("AB", decisions) if ok]

    # The completed read between them was not re-run by either resume.
    assert calls == [{"text": "between"}]

    results = {r.get("name", "ping"): r for r in tool_results(state)}
    for name, ok in zip("AB", decisions):
        assert results[name]["status"] == ("success" if ok else "cancelled")

    assert state["messages"][-1].content == "done"
    assert_history_valid(state["messages"])


def test_immediate_write_is_not_replayed_when_next_call_needs_approval():
    @tool
    def append_columns() -> dict:
        """Stub immediate lookup append."""
        effects.append("append")
        return {"status": "success"}

    model = ScriptedChatModel(script=[
        multi_tool_call(("append_columns", {}), ("gated_write", {"name": "overwrite"})),
        answer("done"),
    ])
    graph = make_graph(model, tools=(append_columns, gated_write))
    cfg = config("immediate-then-gated")
    paused = graph.invoke({"messages": [HumanMessage("append and overwrite")]}, cfg)
    assert paused["__interrupt__"][0].value["seen"] == ["append"]
    state = graph.invoke(Command(resume=True), cfg)

    assert effects == ["append", "overwrite"]
    assert "__interrupt__" not in state
    assert_history_valid(state["messages"])


def test_tool_calls_run_in_the_order_requested():
    model = ScriptedChatModel(script=[
        multi_tool_call(*[("ping", {"text": str(i)}) for i in range(4)]),
        answer("done"),
    ])

    out = make_graph(model).invoke({"messages": [HumanMessage("go")]}, config("order"))

    assert calls == [{"text": str(i)} for i in range(4)]
    kinds = [type(m).__name__ for m in out["messages"]]
    assert kinds == ["HumanMessage", "AIMessage"] + ["ToolMessage"] * 4 + ["AIMessage"]
    assert_history_valid(out["messages"])


@pytest.mark.parametrize("limit", [4, 5, 10, 30])
def test_budget_counts_every_tool_call_in_a_message(limit):
    # Three calls per message now cost three tools steps, not one.
    model = ScriptedChatModel(fallback=lambda messages: multi_tool_call(
        ("ping", {"text": "a"}), ("ping", {"text": "b"}), ("ping", {"text": "c"}),
    ))
    graph = make_graph(model, recursion_limit=limit)

    out = graph.invoke({"messages": [HumanMessage("loop")]}, config(f"multi-budget-{limit}"))

    last = out["messages"][-1]
    assert last.content == STEP_LIMIT_MESSAGE
    assert not last.tool_calls
    assert len(calls) % 3 == 0  # never stopped halfway through a message
    assert_history_valid(out["messages"])
