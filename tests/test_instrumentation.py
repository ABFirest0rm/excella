"""Unit tests: TimingCallbackHandler (offline, scripted model)."""

import time

from langchain_core.messages import HumanMessage
from langchain_core.tools import tool

from excella.graph import build_graph
from excella.instrumentation import TimingCallbackHandler
from excella.schemas import ExcelEnvironment
from fakes import ScriptedChatModel, answer, tool_call


@tool
def inner(x: int = 0) -> dict:
    """Inner tool (like plan_lookup)."""
    time.sleep(0.05)
    return {"inner": x}


@tool
def outer(x: int = 0) -> dict:
    """Outer tool that calls another tool (like execute_lookup)."""
    revalidated = inner.invoke({"x": x})
    time.sleep(0.05)
    return {"outer": revalidated}


def run(script, tools):
    timing = TimingCallbackHandler()
    graph = build_graph(
        ScriptedChatModel(script=script),
        tools,
        environment_provider=lambda: ExcelEnvironment(),
    )
    started = time.perf_counter()
    graph.invoke(
        {"messages": [HumanMessage("go")]},
        {"configurable": {"thread_id": "timing"}, "callbacks": [timing]},
    )
    return timing, time.perf_counter() - started


def test_model_and_tool_calls_are_counted():
    timing, total = run([tool_call("inner"), answer("done")], [inner])
    summary = timing.summary(total)

    assert summary.model_calls == 2
    assert summary.tool_calls == 1
    assert summary.internal_tool_calls == 0
    assert summary.tool_names == ["inner"]
    assert summary.tool_seconds >= 0.05
    assert summary.overhead_seconds >= 0


def test_nested_tool_is_internal_and_not_double_counted():
    timing, total = run([tool_call("outer"), answer("done")], [outer, inner])
    summary = timing.summary(total)

    events = {(e.name, e.internal) for e in timing.events if e.kind == "tool"}
    assert events == {("outer", False), ("inner", True)}

    # Only the agent-requested call counts as a tool call...
    assert summary.tool_calls == 1
    assert summary.internal_tool_calls == 1
    assert summary.tool_names == ["outer"]

    # ...and tool time is the outer duration only (inner is inside it).
    outer_seconds = next(e.seconds for e in timing.events if e.name == "outer")
    assert summary.tool_seconds == outer_seconds
    assert summary.tool_seconds <= total


def test_token_usage_is_summed():
    class UsageModel(ScriptedChatModel):
        def _generate(self, messages, stop=None, run_manager=None, **kwargs):
            result = super()._generate(messages, stop, run_manager, **kwargs)
            result.generations[0].message.usage_metadata = {
                "input_tokens": 100,
                "output_tokens": 10,
                "total_tokens": 110,
                "output_token_details": {"reasoning": 4},
            }
            return result

    timing = TimingCallbackHandler()
    graph = build_graph(
        UsageModel(script=[tool_call("inner"), answer("done")]),
        [inner],
        environment_provider=lambda: ExcelEnvironment(),
    )
    graph.invoke(
        {"messages": [HumanMessage("go")]},
        {"configurable": {"thread_id": "usage"}, "callbacks": [timing]},
    )
    summary = timing.summary(1.0)

    assert (summary.input_tokens, summary.output_tokens, summary.reasoning_tokens) == (200, 20, 8)


def test_format_summary_marks_internal_calls():
    timing, total = run([tool_call("outer"), answer("done")], [outer, inner])
    text = timing.format_summary(total)

    assert "(1 calls, +1 internal)" in text
    assert "tool*" in text
    assert "time not double-counted" in text


def test_reset_clears_events():
    timing, _ = run([answer("hi")], [inner])
    assert timing.events
    timing.reset()
    assert timing.events == []


def test_errors_are_recorded():
    @tool
    def broken() -> str:
        """Always fails."""
        raise ValueError("boom")

    timing = TimingCallbackHandler()
    try:
        broken.invoke({}, config={"callbacks": [timing]})
    except ValueError:
        pass

    assert timing.events[0].error == "ValueError"
