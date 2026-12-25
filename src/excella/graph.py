"""LangGraph construction for the Excella agent.

The graph is a ReAct loop: ``agent`` (model) -> ``tools`` -> ``agent`` until
the model answers without tool calls. When the model requests several tool
calls at once, ``tools`` runs them one per graph step, in order (see
``make_tools_node``).

Construction is lazy so importing this module needs no API key, network or
Excel. Use ``get_graph()`` (or ``from excella.graph import graph``) for the
real agent, and ``build_graph(model=..., environment_provider=...)`` to inject
a scripted model and a fake Excel environment in tests.

Configuration (environment variables, all optional):
    EXCELLA_MODEL            Gemini model name (default gemini-3.5-flash-lite)
    EXCELLA_THINKING_LEVEL   minimal | low | medium | high (default: model's own)
    EXCELLA_LLM_TIMEOUT      seconds per model request (default 60)
    EXCELLA_LLM_MAX_RETRIES  retries on transient provider errors (default 2)
    EXCELLA_RECURSION_LIMIT  graph steps per user turn (default 30)
"""

import json
import logging
import os
from collections.abc import Callable, Sequence
from functools import lru_cache
from typing import Any

from dotenv import load_dotenv
from langchain_core.language_models import BaseChatModel
from langchain_core.messages import AIMessage, AnyMessage, SystemMessage, ToolMessage
from langchain_core.rate_limiters import InMemoryRateLimiter
from langchain_core.runnables import RunnableConfig
from langchain_core.tools import BaseTool
from langgraph.checkpoint.base import BaseCheckpointSaver
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.graph import START, StateGraph
from langgraph.graph.state import CompiledStateGraph
from langgraph.prebuilt import ToolNode, tools_condition

from excella.excel.environment import get_excel_environment
from excella.prompts import build_system_prompt
from excella.schemas import ExcelEnvironment
from excella.state import AgentState
from excella.tools.aggregations import plan_column_aggregation
from excella.tools.calculations import execute_calculation
from excella.tools.cells import DECLINED_MESSAGE, write_cell
from excella.tools.columns import search_columns
from excella.tools.reading import read_cells
from excella.tools.lookups import (
    execute_lookup,
    plan_lookup,
    add_lookup_columns,
)
from excella.tools.charts import create_chart


logger = logging.getLogger(__name__)

DEFAULT_MODEL = "gemini-3.5-flash-lite"
DEFAULT_LLM_TIMEOUT_SECONDS = 60.0
DEFAULT_LLM_MAX_RETRIES = 2
DEFAULT_MAX_RPM = 12

# Each tool call costs two steps (agent + tools), so 30 steps allow about
# 14 tool calls in one user turn: enough for multi-step requests, small
# enough to stop a runaway loop quickly. LangGraph's own default is 10,007.
DEFAULT_RECURSION_LIMIT = 30

STEP_LIMIT_MESSAGE = (
    "I stopped because this request reached its step limit before I "
    "could finish. The results gathered so far are above. Please narrow "
    "the request or ask me to continue."
)

TOOLS: list[BaseTool] = [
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

# Stopping one of these midway may leave the workbook partly modified.
WRITE_TOOLS = {"write_cell", "add_lookup_columns", "create_chart"}

# Results given to requested tool calls that were deliberately not run.
SKIPPED_AFTER_PARTIAL_CHANGE = {
    "status": "skipped",
    "reason": "skipped_after_partial_change",
    "message": (
        "Not run: an earlier action in this response may have left the "
        "workbook partly modified. Do not retry it or change anything else "
        "until the user has checked the workbook and asks again."
    ),
}
SKIPPED_AFTER_CANCELLATION = {
    "status": "skipped",
    "reason": "skipped_after_cancellation",
    "message": (
        "Not run: the user stopped the response with Ctrl+C. Do not run it "
        "unless the user asks again."
    ),
}

@lru_cache(maxsize=None)
def get_rate_limiter(max_rpm: int) -> InMemoryRateLimiter | None:
    """Return a shared rate limiter for the configured RPM."""

    if max_rpm < 0:
        raise ValueError("EXCELLA_MAX_RPM must be non-negative")

    if max_rpm == 0:
        return None

    return InMemoryRateLimiter(
        requests_per_second=max_rpm / 60,
        check_every_n_seconds=0.1,
        max_bucket_size=1,
    )

def get_max_rpm() -> int:
    """Read and validate the configured API request limit."""

    raw_value = os.getenv("EXCELLA_MAX_RPM", str(DEFAULT_MAX_RPM))

    try:
        max_rpm = int(raw_value)
    except ValueError as exc:
        raise ValueError(
            "EXCELLA_MAX_RPM must be a non-negative integer"
        ) from exc

    if max_rpm < 0:
        raise ValueError("EXCELLA_MAX_RPM must be non-negative")

    return max_rpm


def start_rate_limiter_clock() -> None:
    """Start the shared rate limiter's refill clock at application startup.

    A new InMemoryRateLimiter has an empty bucket and only starts counting at
    its first acquire, so the first request of a session would wait a whole
    interval (5 s at 12 RPM). Starting the clock early lets that interval pass
    while the user reads the banner and types. No request is sent, nothing
    blocks, and the configured rate still applies.
    """

    max_rpm = get_max_rpm()
    limiter = get_rate_limiter(max_rpm)

    if limiter is None:
        logger.debug("Rate limiting is disabled (EXCELLA_MAX_RPM=0)")
        return

    # Only a never-used limiter: acquiring from a running one could take a
    # token that a real request needs.
    if limiter.last is not None:
        return

    # On a new limiter this records the start time and returns False.
    limiter.acquire(blocking=False)
    logger.debug(
        "Rate limiter clock started at %d RPM; first request allowed after %.1fs",
        max_rpm,
        60 / max_rpm,
    )


def build_llm() -> BaseChatModel:
    """Create the Gemini chat model from environment configuration."""

    load_dotenv()
    max_rpm = get_max_rpm()

    # Imported here so offline tests never construct a provider client.
    from langchain_google_genai import ChatGoogleGenerativeAI

    return ChatGoogleGenerativeAI(
        model=os.getenv("EXCELLA_MODEL", DEFAULT_MODEL),
        thinking_level=os.getenv("EXCELLA_THINKING_LEVEL") or None,
        timeout=float(
            os.getenv("EXCELLA_LLM_TIMEOUT", DEFAULT_LLM_TIMEOUT_SECONDS)
        ),
        max_retries=int(
            os.getenv("EXCELLA_LLM_MAX_RETRIES", DEFAULT_LLM_MAX_RETRIES)
        ),
        rate_limiter=get_rate_limiter(max_rpm),
    )


def make_agent_node(
    model: Any,
    environment_provider: Callable[[], ExcelEnvironment],
) -> Callable[..., dict[str, Any]]:
    """Create the node that asks the model what to do next."""

    def agent_node(state: AgentState) -> dict:
        """Reason about the request and decide whether tools are needed."""

        environment = environment_provider()
        system_prompt = build_system_prompt(environment)

        messages = [
            SystemMessage(content=system_prompt),
            *state["messages"],
        ]

        response = model.invoke(messages)

        # Stop cleanly near the step budget. Each requested tool call needs
        # one ``tools`` step, then one more step returns to the agent, whose
        # final answer must itself finish before the limit. So with N tool
        # calls, stop at <= N + 1 remaining (N = 1 gives the original <= 2,
        # verified empirically in tests/test_graph.py). Returning a plain
        # message instead of the tool calls keeps the history valid: no
        # AIMessage is left with an unanswered tool call, so the next user
        # turn works normally.
        tool_calls = getattr(response, "tool_calls", None) or []

        if tool_calls and state["remaining_steps"] <= len(tool_calls) + 1:
            return {"messages": [AIMessage(content=STEP_LIMIT_MESSAGE)]}

        return {"messages": [response]}

    return agent_node


def latest_tool_calls(
    messages: Sequence[AnyMessage],
) -> tuple[list[dict[str, Any]], list[ToolMessage]]:
    """The latest AIMessage's unanswered tool calls, and its results so far."""

    for index in range(len(messages) - 1, -1, -1):
        message = messages[index]

        if isinstance(message, AIMessage):
            results = [
                later
                for later in messages[index + 1:]
                if isinstance(later, ToolMessage)
            ]
            answered = {result.tool_call_id for result in results}

            pending = [
                dict(call)
                for call in message.tool_calls
                if call["id"] not in answered
            ]
            return pending, results

    return [], []


def pending_tool_calls(messages: Sequence[AnyMessage]) -> list[dict[str, Any]]:
    """Tool calls in the latest AIMessage that have no ToolMessage yet."""

    return latest_tool_calls(messages)[0]


def may_be_modified(message: ToolMessage) -> bool:
    """Whether a tool reported that it may have left a partial change."""

    try:
        result = json.loads(str(message.content))
    except ValueError:
        return False

    return isinstance(result, dict) and result.get("workbook_may_be_modified") is True


def tool_result(call: dict[str, Any], result: dict[str, Any]) -> ToolMessage:
    """Answer a tool call without running it."""

    return ToolMessage(
        content=json.dumps(result), name=call["name"], tool_call_id=call["id"]
    )


def stop_turn(
    graph: CompiledStateGraph, config: RunnableConfig, *, at_approval: bool
) -> list[ToolMessage]:
    """Close a turn the user stopped with Ctrl+C, without running anything.

    Every unanswered tool call gets a result, so the conversation stays valid
    for the next turn. The first one was waiting for approval or running; the
    rest had not started. Returns the results that were added.
    """

    messages = graph.get_state(config).values.get("messages", [])
    pending, results = latest_tool_calls(messages)

    if not pending and not results:
        return []

    closing = []

    if pending:
        first, *rest = pending

        if at_approval:
            outcome: dict[str, Any] = {
                "status": "cancelled",
                "reason": "overwrite_rejected",
                "message": DECLINED_MESSAGE,
            }
        else:
            outcome = {
                "status": "cancelled",
                "reason": "interrupted",
                "message": (
                    "The user pressed Ctrl+C while this was running, so it "
                    "is not known whether it finished. Do not retry it "
                    "unless the user asks again."
                ),
                "workbook_may_be_modified": first["name"] in WRITE_TOOLS,
            }

        closing = [
            tool_result(first, outcome),
            *(tool_result(call, SKIPPED_AFTER_CANCELLATION) for call in rest),
        ]

    # A step that had just finished may not be checkpointed yet, and
    # update_state would drop it, so its messages are written again.
    # add_messages replaces the ones it already has instead of repeating them.
    start = max(i for i, m in enumerate(messages) if isinstance(m, AIMessage))
    graph.update_state(
        config, {"messages": [*messages[start:], *closing]}, as_node="tools"
    )

    return closing


def make_tools_node(tool_node: ToolNode) -> Callable[..., Any]:
    """Create the node that runs exactly one pending tool call per step.

    Why not hand the whole AIMessage to ToolNode? ToolNode runs every call
    of a message inside one graph step, in parallel threads. LangGraph
    re-runs a whole step when it resumes after interrupt(), so:

    - an approval could be matched to the wrong call (threads reach
      interrupt() in a different order on each run), and
    - a call that had already been approved and written would run, and
      write, again when a later call in the same step paused.

    Running one call per step fixes both. Each completed call's ToolMessage
    is checkpointed before the next call starts, so a resume only re-runs
    the call that is waiting for approval, and each approval belongs to
    exactly one call. It also means a later call sees the workbook as the
    earlier calls left it (e.g. a second chart is placed below the first).

    If a call may have left the workbook partly modified, the calls after it
    are answered as skipped instead of being run on top of it.
    """

    def tools(state: AgentState, config: RunnableConfig) -> Any:
        """Run the first tool call that has no result yet."""

        pending, results = latest_tool_calls(state["messages"])

        if any(may_be_modified(result) for result in results):
            return {
                "messages": [
                    tool_result(call, SKIPPED_AFTER_PARTIAL_CHANGE)
                    for call in pending
                ]
            }

        single_call = AIMessage(content="", tool_calls=[pending[0]])

        return tool_node.invoke({"messages": [single_call]}, config)

    return tools


def route_after_tools(state: AgentState) -> str:
    """Keep running tools until every call of the AIMessage is answered."""

    return "tools" if pending_tool_calls(state["messages"]) else "agent"


def build_graph(
    model: BaseChatModel | None = None,
    tools: Sequence[BaseTool] | None = None,
    *,
    environment_provider: Callable[[], ExcelEnvironment] = get_excel_environment,
    checkpointer: BaseCheckpointSaver | None = None,
    recursion_limit: int | None = None,
) -> CompiledStateGraph:
    """Build and compile the Excella agent graph."""

    tool_list = list(TOOLS if tools is None else tools)
    chat_model = model if model is not None else build_llm()

    builder = StateGraph(AgentState)

    builder.add_node(
        "agent",
        make_agent_node(chat_model.bind_tools(tool_list), environment_provider),
    )
    builder.add_node("tools", make_tools_node(ToolNode(tool_list)))

    builder.add_edge(START, "agent")

    # Route to tools when the model requested any; otherwise finish.
    builder.add_conditional_edges("agent", tools_condition)

    # Run the next pending tool call, or return to the agent when all of
    # the AIMessage's tool calls have results.
    builder.add_conditional_edges(
        "tools", route_after_tools, ["tools", "agent"]
    )

    compiled = builder.compile(
        checkpointer=checkpointer if checkpointer is not None else InMemorySaver()
    )

    limit = recursion_limit or int(
        os.getenv("EXCELLA_RECURSION_LIMIT", DEFAULT_RECURSION_LIMIT)
    )

    return compiled.with_config(recursion_limit=limit)


@lru_cache(maxsize=1)
def get_graph() -> CompiledStateGraph:
    """Return the shared production graph, building it on first use."""

    return build_graph()


def __getattr__(name: str) -> Any:
    # Keeps `from excella.graph import graph` working without building the
    # graph (and requiring an API key) at import time.
    if name == "graph":
        return get_graph()

    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
