"""Unit tests: CLI presentation (normal/debug output, spinner, approvals).

No Excel and no API: a scripted model drives the real agent graph and the
real CLI turn loop, with stub tools.
"""

import io
import itertools
import threading

import pytest
from langchain_core.messages import HumanMessage
from langchain_core.tools import tool
from langgraph.types import StateSnapshot, interrupt
from rich.console import Console

from excella import cli, ui
from excella.graph import build_graph
from excella.schemas import ExcelEnvironment
from fakes import ScriptedChatModel, answer, multi_tool_call

_threads = itertools.count()
EFFECTS: list[str] = []


@pytest.fixture
def screen(monkeypatch):
    """Capture output from a console that behaves like a colour terminal."""

    buffer = io.StringIO()
    monkeypatch.setenv("TERM", "xterm-256color")
    monkeypatch.setattr(ui, "console", Console(
        file=buffer, theme=ui.THEME, width=100, force_terminal=True,
        color_system=None, markup=False, emoji=False, highlight=False,
    ))
    EFFECTS.clear()
    return buffer


def animating() -> bool:
    return any(type(t).__name__ == "_RefreshThread" and t.is_alive()
               and not t.done.is_set() for t in threading.enumerate())


@tool
def write_cell(value: str) -> dict:
    """Stub write that needs approval."""

    decision = interrupt({
        "type": "overwrite_approval", "workbook_id": "1:Book1",
        "sheet_name": "Sales", "address": "E14", "existing_value": 138000.0,
        "existing_formula": "=SUM(E2:E13)", "proposed_value": value,
    })

    if decision is not True:
        return {"status": "cancelled", "reason": "overwrite_rejected"}

    if value == "stale":
        return {"status": "cancelled", "reason": "cell_content_changed"}

    if value == "partial":
        return {"status": "error", "reason": "excel_operation_failed",
                "workbook_may_be_modified": True}

    EFFECTS.append(value)
    return {"status": "success", "secret_marker": "RAW-RESULT"}


@tool
def search_columns(column_name: str) -> dict:
    """Stub read."""

    return {"status": "single_match", "secret_marker": "RAW-RESULT"}


def run(monkeypatch, calls, replies, *, debug=False, final="All **done**."):
    """One CLI turn. ``replies`` answer the approval prompts in order."""

    model = ScriptedChatModel(script=[multi_tool_call(*calls), answer(final)])
    graph = build_graph(model, [write_cell, search_columns],
                        environment_provider=lambda: ExcelEnvironment())
    config = {"configurable": {"thread_id": f"ui-{next(_threads)}"}}
    replies = iter(replies)
    seen_while_asking: list[bool] = []

    def fake_input(prompt):
        seen_while_asking.append(animating())
        reply = next(replies)

        if isinstance(reply, BaseException):
            raise reply

        return reply

    monkeypatch.setattr("builtins.input", fake_input)
    cli.run_turn(graph, {"messages": [HumanMessage("go")]}, config,
                 cli.TimingCallbackHandler(), debug=debug)
    return seen_while_asking


CALLS = [("search_columns", {"column_name": "Sales"}),
         ("write_cell", {"value": "first"}),
         ("write_cell", {"value": "second"})]


def test_normal_mode_shows_answer_and_approvals_but_no_internals(monkeypatch, screen):
    asked = run(monkeypatch, CALLS, ["y", "n"])
    output = screen.getvalue()

    assert asked == [False, False]  # spinner stopped at both prompts
    assert not animating()
    assert EFFECTS == ["first"]
    assert "Excella:" in output and "All done." in output
    assert output.count("Approval required: Overwrite a cell") == 2
    for hidden in ("=== NODE", "TOOL CALLS", "RAW-RESULT", "[timing]", "search_columns"):
        assert hidden not in output
    assert "s\n" in output.split("All done.")[1]  # elapsed time


def test_debug_mode_exposes_diagnostics_without_spinner(monkeypatch, screen):
    started = []
    monkeypatch.setattr(ui.Status, "start", lambda self: started.append(1))

    run(monkeypatch, CALLS, ["y", "y"], debug=True)
    output = screen.getvalue()

    for shown in ("=== NODE: agent ===", "Tool: search_columns", "Arguments:",
                  "RAW-RESULT", "[timing]", "All done."):
        assert shown in output
    assert not started
    assert EFFECTS == ["first", "second"]


@pytest.mark.parametrize("stop", [KeyboardInterrupt(), EOFError()])
def test_interrupt_at_approval_clears_spinner_and_writes_nothing(monkeypatch, screen, stop):
    with pytest.raises(KeyboardInterrupt):
        run(monkeypatch, [("write_cell", {"value": "first"})], [stop])

    assert not animating()
    assert EFFECTS == []


@pytest.mark.parametrize("error", [KeyboardInterrupt, ValueError])
def test_failure_while_working_clears_spinner(monkeypatch, screen, error):
    class Exploding:
        def stream(self, *args, **kwargs):
            assert animating()
            raise error

        def get_state(self, config):
            return StateSnapshot({}, (), config, None, None, None, (), ())

    with pytest.raises(error):
        cli.run_turn(Exploding(), {}, {"configurable": {}}, None)

    assert not animating()


@pytest.mark.parametrize("value, expected", [
    ("stale", "not applied: the cell changed while approval was pending"),
    ("partial", "may have been partly modified"),
])
def test_normal_mode_keeps_safety_warnings(monkeypatch, screen, value, expected):
    run(monkeypatch, [("write_cell", {"value": value})], ["y"])

    assert expected in " ".join(screen.getvalue().split())
    if value == "partial":
        assert "not applied" not in screen.getvalue()


def test_rejection_is_not_reported_as_a_failure(monkeypatch, screen):
    run(monkeypatch, [("write_cell", {"value": "first"})], ["n"])

    assert "not applied" not in screen.getvalue()
    assert EFFECTS == []


def test_status_messages_follow_the_execution_stage(monkeypatch, screen):
    shown = []
    original = ui.Activity._show

    def record(self, message):
        shown.append(message)
        original(self, message)

    monkeypatch.setattr(ui.Activity, "_show", record)
    run(monkeypatch, CALLS, ["y", "n"])

    assert shown == [
        "Thinking…", "Looking through the workbook…",
        "Preparing your change…",      # first write, up to its approval
        "Applying your change…",       # approved
        "Preparing your change…",      # second write
        "Cancelling…",                 # rejected
        "Getting your answer…",
    ]


@pytest.mark.parametrize("raw, shown", [
    ("Tot\x1b[2Jal", "Tot\\x1b[2Jal"),
    ("a\r\nb\tc", "a\\r\\nb\\tc"),
    ("abc\u202egnp", "abc\\u202egnp"),
    ("x\x9b31m\x07", "x\\x9b31m\\x07"),
    ("Café 東京 👩‍💻", "Café 東京 👩‍💻"),
])
def test_clean_escapes_control_characters_only(raw, shown):
    assert ui.clean(raw) == shown


def test_approval_sanitises_display_but_not_the_request(screen):
    request = {
        "type": "overwrite_approval", "workbook_id": "1:B\x1b]0;x\x07",
        "sheet_name": "[bold]T[/bold] :smile:", "address": "E14",
        "existing_value": "To\ntal\x1b[31m", "existing_formula": "To\ntal\x1b[31m",
        "proposed_value": "Sa\x00les",
    }
    original = dict(request)

    ui.print_approval_request(request)
    output = screen.getvalue()

    assert "\x1b" not in output and "\x07" not in output and "\x00" not in output
    assert "To\\ntal\\x1b[31m" in output
    assert "[bold]T[/bold] :smile:" in output  # no markup or emoji parsing
    assert request == original


@pytest.mark.parametrize("value, formula, proposed, expected", [
    (5.0, "5", "=A1", ["Existing content (value: number)", "    5\n",
                       "Proposed content (formula)", "=A1"]),
    ("5 ", "5 ", 5, ["(value: text)", '"5 "', "Proposed content (value: number)"]),
    (True, "TRUE", "TRUE", ["(value: boolean)", "TRUE", '"TRUE"']),
    (3.0, "=1+2", "x", ["Existing content (formula)", "=1+2", "Current result: 3.0"]),
])
def test_overwrite_distinguishes_values_from_formulas(
    screen, value, formula, proposed, expected
):
    ui.print_approval_request({
        "type": "overwrite_approval", "workbook_id": "1:Book1", "sheet_name": "Sales",
        "address": "E14", "existing_value": value, "existing_formula": formula,
        "proposed_value": proposed,
    })
    output = screen.getvalue()

    for text in ["1:Book1", "Sales", "E14", *expected]:
        assert text in output

    # Only existing content has a result; a proposed formula has none yet.
    proposed_part = output.split("Proposed content")[1]
    assert "Current result" not in proposed_part


def test_long_formulas_are_not_broken_by_line_wrapping(screen):
    formula = "=XLOOKUP($A2," + "'Product Catalogue'!$A$2:$A$500," * 5 + '"")'
    ui.print_approval_request({
        "type": "overwrite_approval", "workbook_id": "1:Book1",
        "sheet_name": "Sales", "address": "D2", "existing_value": 5.0,
        "existing_formula": "5", "proposed_value": formula,
    })

    assert formula in screen.getvalue()


def test_markdown_keeps_spreadsheet_text(screen):
    ui.print_response(
        "# Result\n\nLast label <Total>, formula =A1*B1*C1 and `=$A$2*2`.\n\n"
        "**Bold** [docs](http://example.com)\n\x1b[2J"
    )
    output = screen.getvalue()

    for text in ("<Total>", "=A1*B1*C1", "=$A$2*2", "Bold", "http://example.com"):
        assert text in output
    assert "**" not in output
    assert "\x1b[2J" not in output


def test_main_accepts_debug_and_no_timing(monkeypatch, screen):
    seen = {}

    class Session:
        prompts = iter(["hello", "/exit"])

        def __init__(self, *args, **kwargs):
            pass

        def prompt(self, message, **kwargs):
            seen["label"] = message[0][1]
            return next(self.prompts)

    monkeypatch.setattr(cli, "PromptSession", Session)
    monkeypatch.setattr(cli, "get_graph", lambda: object())
    monkeypatch.setattr(cli, "run_turn",
                        lambda g, i, c, timing, debug: seen.update(timing=timing, debug=debug))

    cli.main(["--no-banner", "--no-timing", "--debug"])
    ui.configure_logging(False)

    assert seen == {"label": "Me: ", "timing": None, "debug": True}


def test_gapped_logo_only_changes_glyphs():
    from excella.banner import logo_lines

    solid, gapped = logo_lines(), logo_lines(gaps=True)

    assert gapped == [line.replace("█", "▆") for line in solid]


@pytest.mark.parametrize("env, legacy, window, modern", [
    ({"WT_SESSION": "1"}, False, "", True),
    ({"TERM_PROGRAM": "vscode"}, False, "", True),
    ({"TERM_PROGRAM": "vscode"}, True, "", False),  # conhost started from VS Code
    ({}, False, "CASCADIA_HOSTING_WINDOW_CLASS", True),  # "cmd" from the Run box
    ({}, False, "ConsoleWindowClass", False),
])
def test_modern_terminal_detection(monkeypatch, env, legacy, window, modern):
    import win32gui

    from excella import banner

    for name in ("WT_SESSION", "TERM_PROGRAM"):
        monkeypatch.delenv(name, raising=False)
    for name, value in env.items():
        monkeypatch.setenv(name, value)
    monkeypatch.setattr(banner, "detect_legacy_windows", lambda: legacy)
    monkeypatch.setattr(win32gui, "GetAncestor", lambda *args: 1)
    monkeypatch.setattr(win32gui, "GetClassName", lambda handle: window)

    assert banner.is_modern_terminal() is modern


def test_approval_rules_fall_back_to_ascii(monkeypatch):
    raw = io.BytesIO()
    stream = io.TextIOWrapper(raw, encoding="cp1252", errors="replace")
    monkeypatch.setattr(ui, "console", Console(
        file=stream, theme=ui.THEME, width=80, markup=False, emoji=False,
    ))

    ui.print_approval_request({"type": "something_new", "detail": "x"})
    stream.flush()
    output = raw.getvalue().decode("cp1252")

    assert "?" not in output
    assert "-" * 80 in output
    assert "detail:" in output


def test_cli_states_a_rejection_itself(monkeypatch, screen):
    run(monkeypatch, CALLS, ["y", "n"], final="Something vague.")

    assert screen.getvalue().count(cli.DECLINED_NOTICE) == 1


def test_no_rejection_notice_when_approved(monkeypatch, screen):
    run(monkeypatch, CALLS, ["y", "y"])

    assert "You declined" not in screen.getvalue()
