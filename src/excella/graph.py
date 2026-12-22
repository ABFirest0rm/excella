"""LangGraph construction for the Excella agent.

The graph is a standard ReAct loop: ``agent`` (model) -> ``tools`` -> ``agent``
until the model answers without tool calls.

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

import os
from collections.abc import Callable, Sequence
from functools import lru_cache
from typing import Any

from dotenv import load_dotenv
from langchain_core.language_models import BaseChatModel
from langchain_core.messages import AIMessage, SystemMessage
from langchain_core.rate_limiters import InMemoryRateLimiter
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
from excella.tools.cells import write_cell
from excella.tools.columns import search_columns
from excella.tools.lookups import (
    execute_lookup,
    plan_lookup,
    add_lookup_columns,
)
from excella.tools.charts import plan_chart, create_chart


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
    plan_column_aggregation,
    write_cell,
    execute_calculation,
    plan_lookup,
    execute_lookup,
    add_lookup_columns,
    plan_chart,
    create_chart,
]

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

        # Stop cleanly near the step budget. Honouring a tool call needs
        # two more steps (tools, then agent), and the agent's final answer
        # must itself finish before the limit, so stop at <= 2 remaining
        # (verified empirically in tests/test_graph.py). Returning a plain
        # message instead of the tool call keeps the history valid: no
        # AIMessage is left with an unanswered tool call, so the next user
        # turn works normally.
        if getattr(response, "tool_calls", None) and state["remaining_steps"] <= 2:
            return {"messages": [AIMessage(content=STEP_LIMIT_MESSAGE)]}

        return {"messages": [response]}

    return agent_node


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
    builder.add_node("tools", ToolNode(tool_list))

    builder.add_edge(START, "agent")

    # Route to tools when the model requested any; otherwise finish.
    builder.add_conditional_edges("agent", tools_condition)

    # Return to the agent after tool execution.
    builder.add_edge("tools", "agent")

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
