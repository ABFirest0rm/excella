from typing import Annotated, TypedDict

from langchain_core.messages import AnyMessage
from langgraph.graph.message import add_messages
from langgraph.managed import RemainingSteps


class AgentState(TypedDict):
    """State shared between nodes in the Excella agent."""

    messages: Annotated[list[AnyMessage], add_messages]

    # Managed by LangGraph: steps left before the recursion limit for the
    # current invocation. Lets the agent stop cleanly instead of raising
    # GraphRecursionError with an unanswered tool call in the history.
    remaining_steps: RemainingSteps
