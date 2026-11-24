from typing import TypedDict

from langgraph.graph import StateGraph, START, END
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.types import interrupt, Command
from langgraph.func import task


cell_value = 1234


class TestState(TypedDict):
    status: str


@task
def read_cell():
    print("EXECUTING READ_CELL")
    return cell_value


def approval_node(state: TestState):
    print("\nENTERED APPROVAL NODE")

    # original_value = read_cell().result()

    future = read_cell()

    print("FUTURE TYPE:", type(future))
    print("FUTURE OBJECT:", future)

    original_value = future.result()

    print("RESULT TYPE:", type(original_value))
    print("RESULT:", original_value)

    print("Original value:", original_value)
    print("Current value:", cell_value)

    decision = interrupt({
        "original_value": original_value,
        "question": "Approve overwrite?"
    })

    print("Decision:", decision)

    return {"status": "completed"}


builder = StateGraph(TestState)

builder.add_node("approval", approval_node)
builder.add_edge(START, "approval")
builder.add_edge("approval", END)

graph = builder.compile(checkpointer=InMemorySaver())

config = {
    "configurable": {
        "thread_id": "task-test"
    }
}

result = graph.invoke(
    {"status": "pending"},
    config=config
)

print("\nINTERRUPT REQUEST:")
print(result["__interrupt__"][0].value)

# Simulate someone clearing the Excel cell.
cell_value = None

print("\nCELL VALUE CHANGED TO:", cell_value)

approved = input("Approve? (y/n): ").strip().lower() == "y"

result = graph.invoke(
    Command(resume=approved),
    config=config
)

print("\nFINAL RESULT:")
print(result)