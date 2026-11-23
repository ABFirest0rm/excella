
from typing import TypedDict

from langgraph.graph import StateGraph, START, END
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.types import interrupt, Command


class TestState(TypedDict):
    cell: str
    old_value: str
    new_value: str
    status: str


def approval_node(state: TestState):
    print("Entered approval_node")

    decision = interrupt({
        "question": f"Overwrite {state['cell']}?",
        "old_value": state["old_value"],
        "new_value": state["new_value"],
    })

    print("Human decision:", decision)

    if decision:
        return {"status": "approved"}

    return {"status": "rejected"}


builder = StateGraph(TestState)

builder.add_node("approval", approval_node)
builder.add_edge(START, "approval")
builder.add_edge("approval", END)

graph = builder.compile(checkpointer=InMemorySaver())

config = {"configurable": {"thread_id": "excella-interrupt-test"}}


# First invocation: pause at interrupt()
result = graph.invoke({
    "cell": "E14",
    "old_value": "=SUM(E2:E13)",
    "new_value": "=AVERAGE(E2:E13)",
    "status": "pending",
}, config=config)

print("\nFIRST RESULT:")
print(result)

# Retrieve the interruption request.
if "__interrupt__" in result:
    request = result["__interrupt__"][0].value

    print("\nAPPROVAL REQUEST:")
    print(request)

    user_input = input("\nApprove overwrite? (y/n): ").strip().lower()
    approved = user_input == "y"

    # Resume the SAME graph thread.
    resumed = graph.invoke(
        Command(resume=approved),
        config=config,
    )

    print("\nFINAL RESULT:")
    print(resumed)
