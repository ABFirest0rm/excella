from typing import Annotated, TypedDict

from langchain_core.messages import AnyMessage
from langgraph.graph.message import add_messages


class AgentState(TypedDict):
    """State shared between nodes in the Excella agent."""

    messages: Annotated[list[AnyMessage], add_messages]
