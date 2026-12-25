"""Small test doubles for offline (no Excel, no API) unit tests.

These fake only the narrow surface each tool actually uses. They let us test
deterministic logic offline; Excel-specific behaviour (formula evaluation,
blanks, errors, cross-workbook references, approvals against real cells) is
still verified by the live tests marked ``excel``.
"""

import itertools
from collections.abc import Callable, Iterable
from types import SimpleNamespace
from typing import Any

from langchain_core.language_models import BaseChatModel
from langchain_core.messages import AIMessage, BaseMessage
from langchain_core.outputs import ChatGeneration, ChatResult


# ---------------------------------------------------------------------------
# Scripted chat model
# ---------------------------------------------------------------------------

_ids = itertools.count()


def tool_call(name: str, **args: Any) -> AIMessage:
    """An AIMessage requesting one tool call (unique id each time)."""

    return AIMessage(
        content="",
        tool_calls=[{"name": name, "args": args, "id": f"call_{next(_ids)}"}],
    )


def multi_tool_call(*calls: tuple[str, dict[str, Any]]) -> AIMessage:
    """One AIMessage requesting several tool calls, like Gemini's
    parallel function calling. ``calls`` are ``(name, args)`` pairs."""

    return AIMessage(
        content="",
        tool_calls=[
            {"name": name, "args": args, "id": f"call_{next(_ids)}"}
            for name, args in calls
        ],
    )


def answer(text: str) -> AIMessage:
    return AIMessage(content=text)


class ScriptedChatModel(BaseChatModel):
    """Returns pre-scripted responses and records what it was sent.

    ``script`` items are AIMessages or callables ``(messages) -> AIMessage``.
    When the script runs out, ``fallback`` (a callable) is used if given.
    """

    script: list[Any] = []
    fallback: Callable[[list[BaseMessage]], AIMessage] | None = None
    received: list[list[BaseMessage]] = []

    def _generate(self, messages, stop=None, run_manager=None, **kwargs):  # type: ignore[override]
        self.received.append(list(messages))

        if self.script:
            item = self.script.pop(0)
        elif self.fallback is not None:
            item = self.fallback
        else:
            raise AssertionError("ScriptedChatModel ran out of responses")

        message = item(messages) if callable(item) else item

        # Fresh copy so repeated scripted messages never share an id.
        message = message.model_copy(update={"id": None})

        return ChatResult(generations=[ChatGeneration(message=message)])

    def bind_tools(self, tools: Iterable[Any], **kwargs: Any) -> "ScriptedChatModel":
        return self

    @property
    def _llm_type(self) -> str:
        return "scripted"


def run_tool_in_agent_graph(tool: Any, args: dict[str, Any], *, thread_id: str):
    """Run one tool call through the real agent graph with a scripted model.

    Needed for tools that use LangGraph features (@task, interrupt()), which
    only work inside a graph run. Returns (graph, config, state).
    """

    from langchain_core.messages import HumanMessage

    from excella.graph import build_graph
    from excella.schemas import ExcelEnvironment

    model = ScriptedChatModel(script=[tool_call(tool.name, **args), answer("done")])
    graph = build_graph(model, [tool], environment_provider=lambda: ExcelEnvironment())
    config = {"configurable": {"thread_id": thread_id}}
    state = graph.invoke({"messages": [HumanMessage("run tool")]}, config)
    return graph, config, state


def run_tool_calls_in_agent_graph(
    tools: list[Any],
    calls: list[tuple[str, dict[str, Any]]],
    *,
    thread_id: str,
):
    """Like run_tool_in_agent_graph, but one AIMessage requests every
    call in ``calls`` at once. Returns (graph, config, state)."""

    from langchain_core.messages import HumanMessage

    from excella.graph import build_graph
    from excella.schemas import ExcelEnvironment

    model = ScriptedChatModel(script=[multi_tool_call(*calls), answer("done")])
    graph = build_graph(model, tools, environment_provider=lambda: ExcelEnvironment())
    config = {"configurable": {"thread_id": thread_id}}
    state = graph.invoke({"messages": [HumanMessage("run tools")]}, config)
    return graph, config, state


def tool_results(state: dict[str, Any]) -> list[Any]:
    """Every ToolMessage's parsed JSON content, in order."""

    import json

    from langchain_core.messages import ToolMessage

    return [
        json.loads(m.content)
        for m in state["messages"]
        if isinstance(m, ToolMessage)
    ]


def last_tool_result(state: dict[str, Any]) -> Any:
    """Parse the most recent ToolMessage's JSON content."""

    import json

    from langchain_core.messages import ToolMessage

    message = next(m for m in reversed(state["messages"]) if isinstance(m, ToolMessage))
    return json.loads(message.content)


# ---------------------------------------------------------------------------
# Fake Excel objects
# ---------------------------------------------------------------------------

MAX_ROW = 1048576


class FakeCell:
    def __init__(self, sheet: "FakeSheet", row: int, column: int) -> None:
        self.sheet = sheet
        self.row = row
        self.column = column

    @property
    def api(self) -> Any:
        # Just enough COM for the checks made before a write: an ordinary cell.
        return SimpleNamespace(MergeCells=False, HasArray=False)

    @property
    def value(self) -> Any:
        return self.sheet.values.get((self.row, self.column))

    @value.setter
    def value(self, new_value: Any) -> None:
        self.sheet.values[(self.row, self.column)] = new_value
        self.sheet.formulas.pop((self.row, self.column), None)
        self.sheet.writes.append((self.row, self.column, new_value))

    @property
    def formula(self) -> str:
        if (self.row, self.column) in self.sheet.formulas:
            return self.sheet.formulas[(self.row, self.column)]

        value = self.value
        return "" if value is None else str(value)

    @formula.setter
    def formula(self, new_formula: str) -> None:
        self.sheet.formulas[(self.row, self.column)] = new_formula
        self.sheet.values[(self.row, self.column)] = self.sheet.formula_results.get(
            new_formula, 0
        )
        self.sheet.writes.append((self.row, self.column, new_formula))

    @property
    def shape(self) -> tuple[int, int]:
        return (1, 1)

    @property
    def address(self) -> str:
        from excella.tools.aggregations import column_letter

        return f"${column_letter(self.column)}${self.row}"

    def end(self, direction: str) -> "FakeCell":
        assert direction == "up"
        rows = [
            r for (r, c), v in self.sheet.values.items()
            if c == self.column and r < self.row and v not in (None, "")
        ]
        return FakeCell(self.sheet, max(rows) if rows else 1, self.column)


class _Cells:
    def __init__(self, sheet: "FakeSheet") -> None:
        self._sheet = sheet

    def __call__(self, row: int, column: int) -> FakeCell:
        return FakeCell(self._sheet, row, column)

    @property
    def last_cell(self) -> FakeCell:
        return FakeCell(self._sheet, MAX_ROW, 1)


class FakeSheet:
    """A sparse worksheet: ``rows`` are written from A1."""

    def __init__(self, name: str = "Sheet1", rows: list[list[Any]] | None = None) -> None:
        self.name = name
        self.values: dict[tuple[int, int], Any] = {}
        self.formulas: dict[tuple[int, int], str] = {}
        self.formula_results: dict[str, Any] = {}
        self.writes: list[tuple[int, int, Any]] = []
        self.api = SimpleNamespace(ListObjects=SimpleNamespace(Count=0))

        for r, row in enumerate(rows or [], start=1):
            for c, value in enumerate(row, start=1):
                if value is not None:
                    self.values[(r, c)] = value

    @property
    def cells(self) -> _Cells:
        return _Cells(self)

    @property
    def used_range(self) -> Any:
        last_column = max((c for (_, c) in self.values), default=1)
        return SimpleNamespace(last_cell=SimpleNamespace(column=last_column))

    def range(self, address: Any, end: Any = None) -> Any:
        if isinstance(address, tuple):
            # Only the header-row read used by search_columns: (1,1)..(1,n)
            (r1, c1), (r2, c2) = address, end
            assert r1 == r2 == 1, "FakeSheet supports single-row ranges only"
            values = [self.values.get((1, c)) for c in range(c1, c2 + 1)]
            return SimpleNamespace(value=values if len(values) > 1 else values[0])

        return self._cell(address)

    def _cell(self, address: str) -> FakeCell:
        import re

        match = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", address.upper())
        assert match, f"FakeSheet only supports single cells, got {address}"

        letters, row = match.groups()
        column = 0
        for letter in letters:
            column = column * 26 + (ord(letter) - 64)

        return FakeCell(self, int(row), column)


class _Named(dict):
    """Mapping that raises KeyError like xlwings collections do."""

    def __getitem__(self, key: Any) -> Any:
        return super().__getitem__(key)


class FakeBook:
    def __init__(self, name: str, sheets: list[FakeSheet]) -> None:
        self.name = name
        self.sheets = _Named({sheet.name: sheet for sheet in sheets})


class FakeApp:
    def __init__(self, pid: int, books: list[FakeBook]) -> None:
        self.pid = pid
        self.books = _Named({book.name: book for book in books})


class FakeXlwings:
    """Stands in for the ``xlwings`` module: only ``xw.apps[pid]``."""

    def __init__(self, apps: list[FakeApp]) -> None:
        self.apps = _Named({app.pid: app for app in apps})
