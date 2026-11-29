from langchain_core.messages import HumanMessage
from langgraph.types import Command

from excella.graph import graph


config = {
    "configurable": {
        "thread_id": "excella-test-1"
    }
}


# Conversation loop
while True:

    user_input = input("\nYou: ").strip()

    if user_input.lower() == "exit":
        break

    if not user_input:
        continue

    graph_input = {
        "messages": [HumanMessage(content=user_input)]
    }

    # Graph execution and interrupt loop
    while True:

        pending_interrupt = None

        for update in graph.stream(
            graph_input,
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

            snapshot = graph.get_state(config)

            print("\n=== WORKING CONTEXT ===")
            print(snapshot.values.get("working_context"))

            # print("\n=== MESSAGE COUNT ===")
            # print(len(snapshot.values["messages"]))

            break

        print("\n=== APPROVAL REQUEST ===")
        print(pending_interrupt.value)

        approved = input(
            "Approve overwrite? (y/n): "
        ).strip().lower() == "y"

        graph_input = Command(resume=approved)