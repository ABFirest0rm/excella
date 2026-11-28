from typing import Annotated, TypedDict, NotRequired

from langchain_core.messages import AnyMessage
from langgraph.graph.message import add_messages


class WorkingContext(TypedDict):
    workbook_id: str | None
    sheet_name: str | None
    column_index: int | None
    column_name: str | None


class AgentState(TypedDict):
    """State shared between nodes in the Excella agent."""

    messages: Annotated[list[AnyMessage], add_messages]

    working_context: NotRequired[WorkingContext | None]