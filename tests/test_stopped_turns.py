"""A stopped turn leaves a valid conversation and runs nothing by surprise.

Two ways a turn stops early: the user presses Ctrl+C, or a tool reports that
it may have left the workbook partly modified. Offline: stub tools and a
scripted model, driven through the real graph and the real CLI turn loop.
"""

import io
import itertools
import json

import pytest
from langchain_core.messages import AIMessage, HumanMessage, ToolMessage
from langchain_core.tools import tool
from langgraph.pregel._loop import PregelLoop
from langgraph.types import interrupt
from rich.console import Console

from excella import cli, ui
from excella.graph import build_graph
from excella.schemas import ExcelEnvironment
from fakes import ScriptedChatModel, answer, multi_tool_call, tool_call

_threads = itertools.count()
RAN: list[str] = []


@tool
def write_cell(value: str) -> dict:
    """Stub overwrite: asks first."""

    if interrupt({"type": "overwrite_approval", "workbook_id": "1:B",
                  "sheet_name": "S", "address": "A1", "existing_value": 1.0,
                  "existing_formula": "1", "proposed_value": value}) is not True:
        return {"status": "cancelled", "reason": "overwrite_rejected"}

    RAN.append(value)

    if value == "ctrl-c":
        raise KeyboardInterrupt

    return {"status": "success"}


@tool
def add_lookup_columns(outcome: str) -> dict:
    """Stub write without approval."""

    RAN.append(outcome)

    if outcome == "ctrl-c":
        raise KeyboardInterrupt

    if outcome == "partial":
        return {"status": "error", "reason": "write_verification_failed",
                "workbook_may_be_modified": True}

    if outcome == "clean failure":
        return {"status": "error", "reason": "protected_sheet",
                "workbook_may_be_modified": False}

    return {"status": "success"}


@tool
def read_cells(address: str) -> dict:
    """Stub read."""

    if address == "ctrl-c":
        raise KeyboardInterrupt

    RAN.append(f"read {address}")
    return {"status": "success"}


@pytest.fixture
def screen(monkeypatch):
    buffer = io.StringIO()
    monkeypatch.setattr(ui, "console", Console(
        file=buffer, theme=ui.THEME, width=200, color_system=None,
        markup=False, emoji=False, highlight=False,
    ))
    RAN.clear()
    return buffer


class Session:
    def __init__(self, *script):
        self.model = ScriptedChatModel(script=list(script), received=[])
        self.graph = build_graph(
            self.model, [write_cell, add_lookup_columns, read_cells],
            environment_provider=lambda: ExcelEnvironment(),
        )
        self.config = {"configurable": {"thread_id": f"stopped-{next(_threads)}"}}

    def say(self, text="go"):
        cli.run_turn(self.graph, {"messages": [HumanMessage(text)]}, self.config, None)

    @property
    def messages(self):
        return self.graph.get_state(self.config).values["messages"]

    def results(self):
        return [json.loads(m.content) for m in self.messages if isinstance(m, ToolMessage)]


def assert_valid(messages):
    """Each AIMessage's calls are answered once, in order, right after it."""

    messages = list(messages)

    for index, message in enumerate(messages):
        if isinstance(message, AIMessage) and message.tool_calls:
            wanted = [(c["id"], c["name"]) for c in message.tool_calls]
            replies = messages[index + 1:index + 1 + len(wanted)]
            assert [(getattr(r, "tool_call_id", None), r.name) for r in replies] == wanted

    answered = [m.tool_call_id for m in messages if isinstance(m, ToolMessage)]
    assert len(answered) == len(set(answered))


def reply(monkeypatch, *replies):
    replies = iter(replies)

    def fake_input(_):
        value = next(replies)
        if isinstance(value, BaseException):
            raise value
        return value

    monkeypatch.setattr("builtins.input", fake_input)


# -- Ctrl+C ------------------------------------------------------------------------

@pytest.mark.parametrize("stop", [KeyboardInterrupt(), EOFError()])
def test_ctrl_c_at_approval_cancels_it_and_skips_later_calls(monkeypatch, screen, stop):
    session = Session(
        multi_tool_call(("add_lookup_columns", {"outcome": "ok"}),
                        ("write_cell", {"value": "overwrite"}),
                        ("add_lookup_columns", {"outcome": "later"}),
                        ("read_cells", {"address": "A1"})),
        answer("Hello again."),
    )
    reply(monkeypatch, stop)

    with pytest.raises(KeyboardInterrupt):
        session.say()

    assert RAN == ["ok"]
    assert len(session.model.received) == 1  # stopping asks the model nothing
    assert_valid(session.messages)
    done, cancelled, *skipped = session.results()
    assert done["status"] == "success"
    assert (cancelled["status"], cancelled["reason"]) == ("cancelled", "overwrite_rejected")
    assert [r["reason"] for r in skipped] == ["skipped_after_cancellation"] * 2
    assert "partly modified" not in screen.getvalue()

    # The next turn starts fresh: nothing old runs, and the history is valid.
    session.say("hi")

    assert RAN == ["ok"]
    assert_valid(session.model.received[-1])
    assert len(session.model.received) == 2
    assert session.messages[-1].content == "Hello again."
    assert "Hello again." in screen.getvalue()


def test_an_overwrite_can_be_approved_after_an_earlier_ctrl_c(monkeypatch, screen):
    session = Session(tool_call("write_cell", value="first"),
                      tool_call("write_cell", value="second"), answer("Done."))
    reply(monkeypatch, KeyboardInterrupt(), "y")

    with pytest.raises(KeyboardInterrupt):
        session.say()
    session.say("again")

    assert RAN == ["second"]
    assert_valid(session.messages)


def test_ctrl_c_while_a_tool_works_warns_and_skips_later_calls(screen):
    session = Session(
        multi_tool_call(("add_lookup_columns", {"outcome": "ctrl-c"}),
                        ("add_lookup_columns", {"outcome": "later"})),
        answer("Hello again."),
    )

    with pytest.raises(KeyboardInterrupt):
        session.say()

    assert RAN == ["ctrl-c"]
    assert_valid(session.messages)
    stopped, skipped = session.results()
    assert stopped["reason"] == "interrupted"
    assert stopped["workbook_may_be_modified"] is True
    assert skipped["reason"] == "skipped_after_cancellation"
    assert screen.getvalue().count("may have been partly modified") == 1

    session.say("hi")
    assert_valid(session.model.received[-1])
    assert RAN == ["ctrl-c"]


@pytest.mark.parametrize("stop_after, ran", [
    (1, []),           # the model's message had just arrived
    (2, ["ok"]),       # the first tool had just finished
    (3, ["ok", "read A1"]),  # the last tool had just finished
])
def test_ctrl_c_between_steps_loses_no_result(monkeypatch, screen, stop_after, ran):
    session = Session(
        multi_tool_call(("add_lookup_columns", {"outcome": "ok"}),
                        ("read_cells", {"address": "A1"})),
        answer("Hello again."),
    )
    original, seen = cli._messages, []

    def stop(update):
        seen.append(1)
        if len(seen) == stop_after * 2:  # read twice per update
            raise KeyboardInterrupt
        return original(update)

    monkeypatch.setattr(cli, "_messages", stop)
    with pytest.raises(KeyboardInterrupt):
        session.say()
    monkeypatch.setattr(cli, "_messages", original)

    assert RAN == ran
    assert_valid(session.messages)
    assert [r["status"] for r in session.results()][:len(ran)] == ["success"] * len(ran)

    session.say("hi")
    assert_valid(session.model.received[-1])
    assert RAN == ran


@pytest.mark.parametrize("step, ran", [(2, []), (3, ["ok"]), (4, ["ok", "read A1"])])
def test_ctrl_c_before_a_finished_step_is_saved(monkeypatch, screen, step, ran):
    """LangGraph saves a step in after_tick; Ctrl+C can land just before it."""

    session = Session(
        multi_tool_call(("add_lookup_columns", {"outcome": "ok"}),
                        ("read_cells", {"address": "A1"})),
        answer("Hello again."),
    )
    save, ticks = PregelLoop.after_tick, []

    def after_tick(loop):
        ticks.append(1)
        if len(ticks) == step:
            raise KeyboardInterrupt
        return save(loop)

    with monkeypatch.context() as patch:
        patch.setattr(PregelLoop, "after_tick", after_tick)
        with pytest.raises(KeyboardInterrupt):
            session.say()

    assert RAN == ran
    assert_valid(session.messages)
    assert len(session.results()) == 2
    assert [r["status"] for r in session.results()][:len(ran)] == ["success"] * len(ran)

    session.say("hi")
    assert_valid(session.model.received[-1])
    assert RAN == ran


def test_ctrl_c_while_an_approved_overwrite_runs(monkeypatch, screen):
    session = Session(
        multi_tool_call(("write_cell", {"value": "ctrl-c"}),
                        ("write_cell", {"value": "later"})),
        answer("Hello again."),
    )
    reply(monkeypatch, "y")

    with pytest.raises(KeyboardInterrupt):
        session.say()

    # Approved, so this is no longer a clean cancellation.
    assert [r["reason"] for r in session.results()] == [
        "interrupted", "skipped_after_cancellation"]
    assert "may have been partly modified" in screen.getvalue()

    session.say("hi")
    assert_valid(session.model.received[-1])


def test_ctrl_c_while_reading_does_not_warn(monkeypatch, screen):
    session = Session(tool_call("read_cells", address="ctrl-c"), answer("Hi."))

    with pytest.raises(KeyboardInterrupt):
        session.say()

    assert_valid(session.messages)
    assert "partly modified" not in screen.getvalue()


def test_ctrl_c_while_the_model_thinks_leaves_nothing_to_answer(screen):
    def interrupted(_):
        raise KeyboardInterrupt

    session = Session(interrupted, answer("Hi."))

    with pytest.raises(KeyboardInterrupt):
        session.say()
    session.say("hi")

    assert session.results() == []
    assert session.messages[-1].content == "Hi."


# -- partly modified workbook --------------------------------------------------------

def test_partial_change_skips_the_rest_of_the_response(screen):
    session = Session(
        multi_tool_call(("add_lookup_columns", {"outcome": "ok"}),
                        ("add_lookup_columns", {"outcome": "partial"}),
                        ("write_cell", {"value": "never asked"}),
                        ("read_cells", {"address": "A1"})),
        answer("Please check the workbook."),
        tool_call("add_lookup_columns", outcome="retry"), answer("Added."),
    )
    session.say()

    assert RAN == ["ok", "partial"]
    assert_valid(session.messages)
    assert_valid(session.model.received[-1])
    skipped = session.results()[2:]
    assert [r["reason"] for r in skipped] == ["skipped_after_partial_change"] * 2
    assert all("not run" in r["message"].lower() for r in skipped)
    output = screen.getvalue()
    assert output.count("may have been partly modified. Check it before retrying.") == 1
    assert "Not run: write_cell, read_cells." in output

    # The user has checked and asks again: writing works as usual.
    session.say("I checked, try again")

    assert RAN == ["ok", "partial", "retry"]
    assert_valid(session.messages)


def test_a_failure_that_changed_nothing_does_not_stop_later_calls(screen):
    session = Session(
        multi_tool_call(("add_lookup_columns", {"outcome": "clean failure"}),
                        ("add_lookup_columns", {"outcome": "ok"})),
        answer("Done."),
    )
    session.say()

    assert RAN == ["clean failure", "ok"]
    assert "partly modified" not in screen.getvalue()


# -- what the model is told next -------------------------------------------------------

def play(monkeypatch, session, *typed):
    """Run the real CLI loop on typed lines."""

    lines = iter([*typed, "/exit"])

    class Prompt:
        def __init__(self, **kwargs):
            pass

        def __class_getitem__(cls, item):
            return cls

        def prompt(self, *args):
            return next(lines)

    monkeypatch.setattr(cli, "PromptSession", Prompt)
    monkeypatch.setattr(cli, "get_graph", lambda: session.graph)
    monkeypatch.setattr(cli, "start_rate_limiter_clock", lambda: None)
    thread_id = session.config["configurable"]["thread_id"]
    cli.main(["--no-banner", "--no-timing", "--thread-id", thread_id])


def thinking(_):
    raise KeyboardInterrupt


@pytest.mark.parametrize("stopped", [
    tool_call("write_cell", value="overwrite"),  # Ctrl+C at the approval
    thinking,                                    # Ctrl+C before any tool call
])
def test_next_message_says_the_request_was_cancelled(monkeypatch, screen, stopped):
    session = Session(stopped, answer("One."), answer("Two."))
    reply(monkeypatch, KeyboardInterrupt())

    play(monkeypatch, session, "change both", "just this", "and this")

    sent = [m.content for m in session.messages if isinstance(m, HumanMessage)]
    assert sent == ["change both", f"{cli.STOPPED_NOTE}\njust this", "and this"]
    assert RAN == []


def test_cancelled_notice_starts_on_its_own_line(monkeypatch, screen):
    def fake_input(prompt):
        ui.console.print(prompt, end="")  # like a terminal: no line break
        raise KeyboardInterrupt

    monkeypatch.setattr("builtins.input", fake_input)

    with pytest.raises(KeyboardInterrupt):
        Session(tool_call("write_cell", value="x")).say()

    lines = [line.strip() for line in screen.getvalue().splitlines()]
    assert "Approve? (y/n):" in lines
    assert cli.CANCELLED_NOTICE in lines
