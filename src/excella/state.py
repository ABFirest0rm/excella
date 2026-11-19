
from typing import Annotated, TypedDict

from langchain_core.messages import AnyMessage
from langgraph.graph.message import add_messages


class AgentState(TypedDict):
    """State shared between nodes in the Excella agent."""

    # Conversation history
    messages: Annotated[list[AnyMessage], add_messages]

    # Workbook selected for the current task
    selected_workbook: str | None

    # Primary sheet where the operation happens
    primary_sheet: str | None

    # Additional sheets used as data sources
    referenced_sheets: list[str]
