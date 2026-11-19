
from langchain_core.messages import HumanMessage

from excella.graph import graph
from excella.excel.environment import get_excel_environment
from excella.prompts import build_system_prompt


# Display the current environment
environment = get_excel_environment()
print("\n=== EXCEL ENVIRONMENT ===")
print(build_system_prompt(environment))

# Test request
# user_input = (
#     "Find the column containing sales or revenue "
#     "in the Sales_2026 sheet of Excella_Test_Workbook.xlsx. "
#     "Tell me its column index and header."
# )

user_input = "Which workbook is currently active?"

print("\n=== USER REQUEST ===")
print(user_input)

initial_state = {
    "messages": [HumanMessage(content=user_input)],
    "selected_workbook": None,
    "primary_sheet": None,
    "referenced_sheets": [],
}

# Stream graph updates to observe individual nodes
for update in graph.stream(initial_state, stream_mode="updates"):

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
