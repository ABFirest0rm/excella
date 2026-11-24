from langchain_core.messages import HumanMessage
from langgraph.types import Command

from excella.graph import graph
# from excella.excel.environment import get_excel_environment
# from excella.prompts import build_system_prompt


# Display the current environment
# environment = get_excel_environment()
# print("\n=== EXCEL ENVIRONMENT ===")
# print(build_system_prompt(environment))

# Test request
user_input = "Write the number 5678 into cell E15 of Sales_2026."

print("\n=== USER REQUEST ===")
print(user_input)

initial_state = {
    "messages": [HumanMessage(content=user_input)],
    "selected_workbook": None,
    "primary_sheet": None,
    "referenced_sheets": [],
}

config = {
    "configurable": {
        "thread_id": "excella-test-1"
    }
}

# Stream graph updates to observe individual nodes
graph_input = initial_state

while True:

    pending_interrupt = None

    for update in graph.stream(graph_input,
        config=config,
        stream_mode="updates",
    ):

        if "__interrupt__" in update:
            pending_interrupt = update["__interrupt__"][0]
            break

        for node_name, node_output in update.items():
            print(f"\n=== NODE: {node_name} ===")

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

    if pending_interrupt is None:
        break

    print("\n=== APPROVAL REQUEST ===")
    print(pending_interrupt.value)

    approved = input(
        "Approve overwrite? (y/n): "
    ).strip().lower() == "y"

    graph_input = Command(resume=approved)
