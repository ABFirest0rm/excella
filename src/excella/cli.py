"""Interactive debugging runner for the Excella agent.

    uv run python -m excella.cli            # or: uv run excella
    uv run python -m excella.cli --no-timing

Prints every agent and tool step, asks for approval when a tool interrupts
(e.g. an occupied-cell overwrite), and prints per-turn latency.
Type "exit" to quit.

This replaces the REPL that previously lived in tests/test_graph.py, so
pytest never runs interactive input during collection.
"""

import argparse
import uuid
from time import perf_counter

import os
from importlib.metadata import PackageNotFoundError, version

from dotenv import load_dotenv
from langchain_core.messages import HumanMessage
from langchain_core.exceptions import ModelRateLimitError
from langgraph.errors import GraphRecursionError
from langgraph.types import Command

from excella.banner import BannerInfo, print_banner
from excella.graph import DEFAULT_MODEL, get_graph
from excella.instrumentation import TimingCallbackHandler
from excella.tools.aggregations import column_letter

from prompt_toolkit import PromptSession
from prompt_toolkit.completion import WordCompleter

SLASH_COMMANDS = {
    "/exit": "Exit Excella",
}

def banner_info() -> BannerInfo:
    """Collect the real session details shown in the startup banner."""

    try:
        package_version = version("excella")
    except PackageNotFoundError:
        package_version = "dev"

    try:
        from excella.excel.environment import get_excel_environment

        workbook_count: int | None = len(get_excel_environment().workbooks)
    except Exception:  # noqa: BLE001 - Excel not running or not installed
        workbook_count = None

    return BannerInfo(
        version=package_version,
        model=os.getenv("EXCELLA_MODEL", DEFAULT_MODEL),
        thinking_level=os.getenv("EXCELLA_THINKING_LEVEL") or None,
        workbook_count=workbook_count,
    )


def _print_update(update: dict) -> None:
    for node_name, node_output in update.items():
        print(f"\n=== NODE: {node_name} ===")

        if not isinstance(node_output, dict):
            continue

        for message in node_output.get("messages", []):
            if message.type == "ai":
                if message.tool_calls:
                    print("TOOL CALLS:")
                    for call in message.tool_calls:
                        print(f"  Tool: {call['name']}")
                        print(f"  Arguments: {call['args']}")
                else:
                    print("AI RESPONSE:")
                    print(message.text)

            elif message.type == "tool":
                print("TOOL RESULT:")
                print(message.content)


def print_approval_request(request: dict) -> None:
    """Display the proposed Excel modification."""

    print("\n=== APPROVAL REQUEST ===")

    if request.get("type") == "chart_creation_approval":
        print("Operation: Create native Excel chart")
        print(f"Workbook: {request['workbook_id']}")
        print(f"Source: {request['source_sheet']}")
        print(f"Destination: {request['destination_sheet']}")
        print(f"Placement: {request['address']}")
        print(f"Type: {request['chart_type']}")
        print(f"Title: {request['chart_title']}")

        start = request["start_row"]
        end = request["end_row"]

        category = column_letter(request["category_column"])

        print(
            f"\nCategories: {request['category']} "
            f"({category}{start}:{category}{end}, "
            f"{request['point_count']} rows)"
        )
        print(f"  First: {request['first_category']}")
        print(f"  Last:  {request['last_category']}")
        print(
            "  Every row in this range is charted as-is. Check that "
            "the first and last rows are data, not headers or totals."
        )

        print("\nSeries:")

        for header, index in zip(
            request["series"],
            request["series_columns"],
        ):
            column = column_letter(index)

            print(f"  {header} ({column}{start}:{column}{end})")

        if request["will_create_sheet"]:
            print("\nA new worksheet will be created.")
            print("The worksheet may remain if chart creation fails.")

        print("\nExisting cell values will not be overwritten.")
        print("The chart will remain linked to its source data.")

        return

    if request.get("type") != "column_range_fill_approval":
        print(request)
        return

    print("Operation: Append formula columns")
    print(f"Workbook:  {request['workbook_id']}")
    print(f"Worksheet: {request['sheet_name']}")
    print(f"Range:     {request['address']}")
    print(f"Cells:     {request['cell_count']}")
    print("Overwrite: No")

    print("\nProposed columns:")

    for header, formula in zip(
        request["headers"],
        request["formulas"],
    ):
        print(f"  {header}")
        print(f"    {formula}")

    print("\nExisting cells will not be overwritten.")
    print("New data cells will use General number formatting.")
    print("New headers inherit adjacent formatting using the clipboard.")
    print("New columns will be auto-fitted.")


def run_turn(graph, graph_input, config, timing: TimingCallbackHandler | None) -> None:
    """Run one user turn, including any approval round trips."""

    started = perf_counter()

    if timing is not None:
        timing.reset()
        config = {**config, "callbacks": [timing]}

    while True:
        pending_interrupt = None

        for update in graph.stream(graph_input, config=config, stream_mode="updates"):
            if "__interrupt__" in update:
                pending_interrupt = update["__interrupt__"][0]
                break

            _print_update(update)

        if pending_interrupt is None:
            break

        print_approval_request(pending_interrupt.value)

        approved = input("Approve? (y/n): ").strip().lower() == "y"
        graph_input = Command(resume=approved)

    if timing is not None:
        print("\n" + timing.format_summary(perf_counter() - started))


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Excella interactive runner")
    parser.add_argument("--no-timing", action="store_true", help="hide latency output")
    parser.add_argument("--thread-id", default=None, help="conversation thread id")
    parser.add_argument("--no-banner", action="store_true", help="skip the startup banner")
    args = parser.parse_args(argv)

    load_dotenv()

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
    )

    while True:
        try:
            user_input = session.prompt("\nYou: ").strip()
        except (EOFError, KeyboardInterrupt):
            break

        if user_input.lower() == "/exit":
            break

        if not user_input:
            continue

        try:
            run_turn(graph, {"messages": [HumanMessage(content=user_input)]}, config, timing)

        except GraphRecursionError:
            # The agent's own step budget should prevent this; kept as a
            # safety net so the session survives.
            print("\n[error] The request exceeded the graph step limit.")

        except KeyboardInterrupt:
            print("\n[interrupted]")

        except ModelRateLimitError:
            print("\n[error] API rate limit or quota exceeded.")
            print("Try again later or check your API quota.")
            print("If this request involved Excel changes, "
                "check the workbook before retrying.")

        except Exception as exc:  # noqa: BLE001 - keep the REPL alive
            print(f"\n[error] {type(exc).__name__}: {exc}")


if __name__ == "__main__":
    main()
