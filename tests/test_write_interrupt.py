from pprint import pprint
from typing import TypedDict

from langgraph.graph import StateGraph, START, END
from langgraph.checkpoint.memory import InMemorySaver
from langgraph.types import Command

from excella.excel.environment import get_excel_environment
from excella.tools.cells import write_cell


class TestState(TypedDict):
    workbook_id: str
    result: dict

print(type(write_cell))

def writer_node(state: TestState):
    result = write_cell.invoke({
        "workbook_id": state["workbook_id"],
        "sheet_name": "Sales_2026",
        "cell_address": "E14",
        "value": "=SUM(E2:E13)",
    })

    return {"result": result}


builder = StateGraph(TestState)

builder.add_node("writer", writer_node)
builder.add_edge(START, "writer")
builder.add_edge("writer", END)

graph = builder.compile(checkpointer=InMemorySaver())

config = {
    "configurable": {
        "thread_id": "write-interrupt-test"
    }
}


environment = get_excel_environment()

workbook = next(
    (
        wb for wb in environment.workbooks
        if wb.name == "Excella_Test_Workbook.xlsx"
    ),
    None,
)

if workbook is None:
    raise RuntimeError("Open the test workbook first.")


result = graph.invoke({
    "workbook_id": workbook.id,
    "result": {},
}, config=config)


if "__interrupt__" in result:
    request = result["__interrupt__"][0].value

    print("\nAPPROVAL REQUEST:")
    pprint(request)

    approved = input("\nApprove overwrite? (y/n): ").strip().lower() == "y"

    result = graph.invoke(
        Command(resume=approved),
        config=config,
    )


print("\nFINAL RESULT:")
pprint(result)