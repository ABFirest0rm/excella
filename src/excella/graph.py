
import os

from dotenv import load_dotenv
from langchain_core.messages import SystemMessage
from langchain_google_genai import ChatGoogleGenerativeAI
from langgraph.graph import StateGraph, START
from langgraph.prebuilt import ToolNode, tools_condition
from langgraph.checkpoint.memory import InMemorySaver
from langchain_core.messages import HumanMessage


from excella.state import AgentState
from excella.prompts import build_system_prompt
from excella.excel.environment import get_excel_environment
from excella.tools.columns import search_columns
from excella.tools.aggregations import plan_column_aggregation
from excella.tools.cells import write_cell
from excella.tools.calculations import execute_calculation


load_dotenv()

# 1. Register tools
tools = [
    search_columns,
    plan_column_aggregation,
    write_cell,
    execute_calculation,
]

# 2. Initialize Gemini
llm = ChatGoogleGenerativeAI(
    model=os.getenv("EXCELLA_MODEL", "gemini-3.5-flash-lite")
)

# 3. Give Gemini access to tool definitions
llm_with_tools = llm.bind_tools(tools)


def agent_node(state: AgentState) -> dict:
    """Reason about the request and decide whether tools are needed."""

    environment = get_excel_environment()
    system_prompt = build_system_prompt(environment)

    working_context = state.get("working_context")

    system_prompt += f"\nCurrent working context:\n{working_context}"

    # history = state["messages"]

    # last_human_index = next(
    #     i for i in range(len(history) - 1, -1, -1)
    #     if isinstance(history[i], HumanMessage)
    #     )

    # current_turn = history[last_human_index:]

    messages = [
        SystemMessage(content=system_prompt),
        *state["messages"],
    ]

    response = llm_with_tools.invoke(messages)

    return {"messages": [response]}


tool_node = ToolNode(tools)


# 4. Build the graph
builder = StateGraph(AgentState)

builder.add_node("agent", agent_node)
builder.add_node("tools", ToolNode(tools))

builder.add_edge(START, "agent")

# 5. Route based on whether the LLM requested a tool
builder.add_conditional_edges(
    "agent",
    tools_condition,
)

# 6. Return to the agent after tool execution
builder.add_edge("tools", "agent")

graph = builder.compile(
    checkpointer=InMemorySaver()
)
