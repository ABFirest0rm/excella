"""Interactive runner for the Excella agent.

    uv run python -m excella.cli            # or: uv run excella
    uv run python -m excella.cli --debug    # nodes, tool calls and results
    uv run python -m excella.cli --no-timing

Shows the agent's answers, asks for approval when a tool interrupts (e.g.
an occupied-cell overwrite), and prints the elapsed time of each turn.
Type "/exit" to quit.

This replaces the REPL that previously lived in tests/test_graph.py, so
pytest never runs interactive input during collection.
"""

import argparse
import json
import os
import sys
import uuid
from time import perf_counter
from importlib.metadata import PackageNotFoundError, version

from dotenv import load_dotenv
from langchain_core.messages import HumanMessage
from langchain_core.exceptions import ModelRateLimitError
from langgraph.errors import GraphRecursionError
from langgraph.types import Command

from excella import ui
from excella.banner import BannerInfo, print_banner
from excella.graph import (
    DEFAULT_MODEL,
    get_graph,
    may_be_modified,
    start_rate_limiter_clock,
    stop_turn,
)
from excella.instrumentation import TimingCallbackHandler
from excella.ui import print_approval_request
from excella.undo import MAX_ENTRIES, UndoBlockedError, history

from prompt_toolkit import PromptSession
from prompt_toolkit.completion import WordCompleter
from prompt_toolkit.styles import Style

SLASH_COMMANDS = {
    "/undo": "Undo Excella's last change",
    "/redo": "Redo the change just undone",
    "/exit": "Exit Excella",
}

PROMPT_STYLE = Style.from_dict({
    "label": f"bold {ui.ACCENT}",
    "completion-menu.completion": "bg:#1e1e1e #d0d0d0",
    "completion-menu.completion.current": f"bg:{ui.ACCENT} #000000",
    "completion-menu.meta.completion": "bg:#1e1e1e #808080",
    "completion-menu.meta.completion.current": f"bg:{ui.ACCENT} #000000",
})

# Shown when an approved change could not be applied.
NOT_APPLIED_REASONS = {
    "cell_content_changed": "the cell changed while approval was pending",
}

DECLINED_NOTICE = "You declined. Excella made no changes for this operation."
CANCELLED_NOTICE = "Cancelled. The cell was not overwritten."

# Sent with the user's next message. Without it the model still sees the
# stopped request in the conversation and may finish it unasked.
STOPPED_NOTE = (
    "[Excella: the user stopped the previous request with Ctrl+C. It is "
    "cancelled. Do not finish any part of it, now or later, unless the user "
    "asks for that part again.]"
)
PARTIAL_CHANGE_WARNING = (
    "The workbook may have been partly modified. Check it before retrying."
)


class ApprovalCancelled(KeyboardInterrupt):
    """Ctrl+C at an approval prompt."""


def banner_info() -> BannerInfo:
    """Collect the real session details shown in the startup banner."""

    try:
        package_version = version("excella")
    except PackageNotFoundError:
        package_version = "dev"

    excel_open: bool | None = None

    try:
        from excella.excel.environment import (
            get_excel_environment,
            has_visible_excel_window,
        )

        workbook_count: int | None = len(get_excel_environment().workbooks)

        if workbook_count == 0:
            excel_open = has_visible_excel_window()
    except Exception:  # noqa: BLE001 - the query itself failed
        workbook_count = None

    return BannerInfo(
        version=package_version,
        model=os.getenv("EXCELLA_MODEL", DEFAULT_MODEL),
        workbook_count=workbook_count,
        excel_open=excel_open,
    )


def _messages(update: dict):
    for node_output in update.values():
        if isinstance(node_output, dict):
            yield from node_output.get("messages", [])


def _print_diagnostics(update: dict) -> None:
    """--debug: node names, tool calls with arguments, and tool results."""

    for node_name, node_output in update.items():
        ui.print_diagnostic(f"\n=== NODE: {node_name} ===", heading=True)

        if not isinstance(node_output, dict):
            continue

        for message in node_output.get("messages", []):
            if message.type == "ai" and message.tool_calls:
                ui.print_diagnostic("TOOL CALLS:")

                for call in message.tool_calls:
                    ui.print_diagnostic(f"  Tool: {call['name']}")
                    ui.print_diagnostic(f"  Arguments: {call['args']}")

            elif message.type == "tool":
                ui.print_diagnostic("TOOL RESULT:")
                ui.print_diagnostic(str(message.content))


def _tool_warnings(content: object, *, approved: bool) -> list[str]:
    """Safety-relevant facts in a tool result that must not be hidden."""

    try:
        result = json.loads(str(content))
        status = result.get("status")
    except (ValueError, AttributeError):
        return []

    warnings = []

    if (
        approved and status in ("error", "cancelled")
        and not result.get("workbook_may_be_modified")
    ):
        reason = str(result.get("reason", status))
        explanation = NOT_APPLIED_REASONS.get(reason, reason.replace("_", " "))
        warnings.append(f"The approved change was not applied: {explanation}.")

    if result.get("workbook_may_be_modified"):
        warnings.append(PARTIAL_CHANGE_WARNING)

    return warnings


def _skipped_calls(messages) -> str | None:
    """Name the calls that a partial change prevented from running."""

    names = [
        message.name
        for message in messages
        if message.type == "tool"
        and '"skipped_after_partial_change"' in str(message.content)
    ]

    return f"Not run: {', '.join(names)}." if names else None


def run_turn(
    graph,
    graph_input,
    config,
    timing: TimingCallbackHandler | None,
    *,
    debug: bool = False,
) -> None:
    """Run one user turn. Ctrl+C ends it, leaving a valid conversation."""

    try:
        _run_turn(graph, graph_input, config, timing, debug=debug)

    except KeyboardInterrupt as stopped:
        at_approval = isinstance(stopped, ApprovalCancelled)
        results = stop_turn(graph, config, at_approval=at_approval)

        if at_approval:
            ui.console.print()  # leave the "Approve? (y/n):" line
            ui.print_notice(CANCELLED_NOTICE)
        elif any(may_be_modified(result) for result in results):
            ui.print_warning(PARTIAL_CHANGE_WARNING)

        raise


def _run_turn(graph, graph_input, config, timing, *, debug: bool) -> None:
    """Stream one turn, including any approval round trips."""

    started = perf_counter()
    waiting = 0.0  # time spent at approval prompts
    approved = False  # the pending tool result follows an approval

    # Debug output streams continuously, so no spinner is drawn over it.
    activity = ui.Activity(enabled=not debug)
    callbacks = [*config.get("callbacks", []), activity]

    if timing is not None:
        timing.reset()
        callbacks.append(timing)

    config = {**config, "callbacks": callbacks}

    while True:
        pending_interrupt = None

        with activity.running():
            for update in graph.stream(graph_input, config=config, stream_mode="updates"):
                if "__interrupt__" in update:
                    pending_interrupt = update["__interrupt__"][0]
                    break

                if debug:
                    _print_diagnostics(update)

                skipped = _skipped_calls(_messages(update))

                if skipped:
                    activity.stop()
                    ui.print_warning(skipped)
                    activity.start()

                for message in _messages(update):
                    if message.type == "tool":
                        warnings = _tool_warnings(message.content, approved=approved)
                        approved = False

                        if warnings:
                            activity.stop()

                            for warning in warnings:
                                ui.print_warning(warning)

                            activity.start()

                    elif message.type == "ai" and not message.tool_calls:
                        activity.stop()
                        ui.print_response(message.text)

        if pending_interrupt is None:
            break

        asked = perf_counter()

        try:
            print_approval_request(pending_interrupt.value)
            approved = input("Approve? (y/n): ").strip().lower() == "y"
        except (KeyboardInterrupt, EOFError):
            # Windows can report Ctrl+C at a prompt as end-of-input.
            raise ApprovalCancelled from None

        waiting += perf_counter() - asked

        # Said by the CLI itself, so it does not depend on the model.
        if not approved:
            ui.print_notice(DECLINED_NOTICE)

        activity.resume(approved)
        graph_input = Command(resume=approved)

    if timing is None:
        return

    elapsed = perf_counter() - started

    if debug:
        ui.print_diagnostic("\n" + timing.format_summary(elapsed))
    else:
        ui.print_elapsed(elapsed - waiting)


def run_history_command(command: str) -> str | None:
    """Handle /undo or /redo locally; the model is not called.

    Returns a note for the model's next turn when the workbook changed. It
    names sheets and cell addresses only, never workbook content.
    """

    action = command.lstrip("/")
    history.take_notice()  # never ask about an entry that is no longer valid
    step = history.undo if action == "undo" else history.redo
    stack = history.undo_stack if action == "undo" else history.redo_stack
    description = stack[-1].description if stack else ""

    if action == "undo" and stack and stack[-1].confirm:
        ui.print_warning(stack[-1].confirm())

        try:
            answer = input("Remove it? (y/n): ").strip().lower()
        except (EOFError, KeyboardInterrupt):
            answer = ""

        if answer != "y":
            ui.print_notice("Nothing was changed. The chart can still be undone.")
            return None

    try:
        done = step()

    except UndoBlockedError as exc:
        ui.print_warning(f"Nothing was changed. {exc}")
        return None

    except KeyboardInterrupt:
        ui.print_warning(
            f"The {action} was interrupted. Check the workbook. "
            "Undo history was cleared."
        )
        return f"[Excella: a /{action} was interrupted; recheck the workbook.]"

    except Exception as exc:  # noqa: BLE001 - keep the REPL alive
        ui.print_error(
            f"The {action} did not finish. {exc}",
            "Check the workbook. Undo history was cleared.",
        )
        return f"[Excella: a /{action} did not finish; recheck the workbook.]"

    if done is None:
        reason = f" {history.lost_reason}" if history.lost_reason else ""

        if not reason and action == "undo" and history.evicted:
            reason = f" Only the last {MAX_ENTRIES} changes are kept."
        ui.print_notice(f"Nothing to {action}.{reason}")
        return None

    ui.print_notice(f"{action.title()} done: {done}")

    return (
        f"[Excella: the user ran /{action} on: {description}. "
        "Read the workbook again before relying on earlier results.]"
    )


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Excella interactive runner")
    parser.add_argument(
        "--debug", action="store_true",
        help="show graph steps, tool calls, results and detailed timing",
    )
    parser.add_argument("--no-timing", action="store_true", help="hide latency output")
    parser.add_argument("--thread-id", default=None, help="conversation thread id")
    parser.add_argument("--no-banner", action="store_true", help="skip the startup banner")
    args = parser.parse_args(argv)

    load_dotenv()
    ui.configure_logging(args.debug)

    # Never crash on a character the console's encoding cannot show.
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")

    start_rate_limiter_clock()

    if not args.no_banner:
        print_banner(banner_info())

    graph = get_graph()
    timing = None if args.no_timing else TimingCallbackHandler()
    config = {"configurable": {"thread_id": args.thread_id or f"excella-{uuid.uuid4()}"}}

    session: PromptSession[str] = PromptSession(
        completer=WordCompleter(
            list(SLASH_COMMANDS),
            meta_dict=SLASH_COMMANDS,
            ignore_case=True,
            sentence=True,
        ),
        complete_while_typing=True,
        style=PROMPT_STYLE,
    )

    notes: list[str] = []  # tells the model about /undo, /redo and Ctrl+C

    while True:
        try:
            ui.console.print()
            user_input = session.prompt([("class:label", "Me: ")]).strip()
        except (EOFError, KeyboardInterrupt):
            break

        if user_input.lower() == "/exit":
            break

        if not user_input:
            continue

        if user_input.lower() in ("/undo", "/redo"):
            note = run_history_command(user_input.lower())

            if note:
                notes.append(note)

            continue

        content = "\n".join([*notes, user_input])
        notes.clear()

        try:
            run_turn(
                graph,
                {"messages": [HumanMessage(content=content)]},
                config,
                timing,
                debug=args.debug,
            )

        except GraphRecursionError:
            # The agent's own step budget should prevent this; kept as a
            # safety net so the session survives.
            ui.print_error("The request exceeded the graph step limit.")

        except KeyboardInterrupt:
            ui.print_warning("Interrupted.")
            notes.append(STOPPED_NOTE)

        except ModelRateLimitError:
            ui.print_error(
                "API rate limit or quota exceeded.",
                "Try again later or check your API quota.",
                "If this request involved Excel changes, "
                "check the workbook before retrying.",
            )

        except Exception as exc:  # noqa: BLE001 - keep the REPL alive
            ui.print_error(f"{type(exc).__name__}: {exc}")

        finally:
            lost = history.take_notice()

            if lost:
                ui.print_warning(f"Undo history was cleared. {lost}")


if __name__ == "__main__":
    main()
