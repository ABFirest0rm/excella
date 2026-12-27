<p align="center">
  <img src="assets/excella-logo.svg" alt="Excella logo" width="140">
</p>

<h1 align="center">Excella</h1>

<p align="center">
  <strong>An agentic coworker for Excel.</strong><br>
  Just ask in plain English, and Excella works alongside you.<br>
  Built with LangGraph, Gemini and xlwings.
</p>

<p align="center">
  <a href="https://github.com/ABFirest0rm/excella/actions/workflows/ci.yml"><img src="https://github.com/ABFirest0rm/excella/actions/workflows/ci.yml/badge.svg" alt="CI status"></a>
</p>

<p align="center">
  <img src="assets/demo-build.gif" alt="Excella adds XLOOKUP columns to a sheet, then creates a column chart" width="100%">
  <br>
  <sub>Demos are trimmed and sped up to shorten API wait times.</sub>
</p>

## What it can do

Excella works live in your open workbooks, from a terminal next to Excel.

| Ask | Excella |
|---|---|
| "Add product name and unit price to the Orders sheet" | Adds live `XLOOKUP` columns beside your data |
| "Make a column chart of stock by product name" | Creates a native, editable Excel chart |
| `/undo` and `/redo` | Reverses or reapplies Excella's own changes, without calling the model |
| "Put =SUM(E2:E13) in E14" | Writes to an empty cell directly, or asks before overwriting |
| "Which sheets have a Product ID column?" | Searches headers across your open workbooks |
| "What's in cell F2?" | Reads the value and the formula behind it |
| "What's the average of the Sales column?" | Calculates it in Excel without writing to the sheet |
| "What's the total of the Refund column in Returns.xlsx?" | Works in any open workbook you name |
| "What's the unit price of P101?" | Runs an `XLOOKUP` and tells you the answer |

**Several workbooks open?** Excella finds columns across all of them, and reads, calculates, edits or charts in the one you name. A question can also look up a value in another workbook in the same Excel instance. New lookup columns use data from their own workbook.

## How it works

**Gemini decides what to do. Python controls how it happens.** In a [LangGraph](https://docs.langchain.com/oss/python/langgraph/overview) agent, Gemini picks typed tools and their arguments. Python validates the calls, asks before overwriting, and works with live Excel through [xlwings](https://www.xlwings.org/).

```mermaid
flowchart TB
    U([You]) <--> A["Agent<br/>(Gemini)"]
    A <--> T[Tools]
    T <--> D[Reads, new data<br/>and charts]
    T --> C[Overwrites]
    C --> P[You approve]
    P --> V[Recheck<br/>live workbook]
    D <--> X[(MS Excel)]
    V --> X
```

- **Tool calling.** The model picks the tool and arguments. Code builds the lookup formulas and chooses where new columns and charts go. Tool calls run one at a time, so each approval belongs to exactly one overwrite.
- **Human approval.** Overwriting a cell (including one holding an error such as `#N/A`) pauses the graph with LangGraph's `interrupt()`. You see the old and new content, and only `y` approves. The model has no way to approve its own change. New columns and charts only go into free space, so they don't ask.
- **Revalidation.** The workbook can change while you decide, so Excella checks the cell again after you approve. If it has changed, it stops and writes nothing, as shown below. Lookup appends recheck their source and destination before writing; charts recheck their source and placement before creation.
- **Undo and redo.** Excella remembers up to 20 of its own cell writes, lookup columns and charts per session, subject to a 50 MiB snapshot budget. Before reversing one, it checks the live workbook and stops if it detects a later edit that would be lost. Undoing a chart on the source sheet asks you first, because some later chart edits can't be detected.
- **Write checks.** Excella rejects known ignored writes, such as to a cell hidden inside a merge, and reads back cell contents after writing.

<p align="center">
  <img src="assets/demo-guard.gif" alt="A cell changes while Excella waits for approval, so Excella refuses to overwrite it" width="100%">
</p>

## Quick start

You need Windows, desktop Excel with `XLOOKUP` (Microsoft 365 or Excel 2021 or later), [uv](https://docs.astral.sh/uv/) and a [Gemini API key](https://aistudio.google.com/apikey).

```powershell
git clone https://github.com/ABFirest0rm/excella.git
cd excella
uv sync
Copy-Item .env.example .env   # then set GEMINI_API_KEY in .env
```

Open a workbook in Excel, then start Excella:

```powershell
uv run excella
```

Type a request, or use `/undo`, `/redo` and `/exit`. Press Ctrl+C to stop a request; at an approval, that cancels the overwrite. Column headers go in row 1, with data from row 2.

Excella uses `gemini-3.5-flash-lite` by default; set `EXCELLA_MODEL` in `.env` to try another Gemini model. Response time depends on the Gemini API.

## Safety and privacy

> [!WARNING]
> **Only cell overwrites ask for write approval. Writes to empty cells, including formulas, go straight in.** Undoing a chart on an existing sheet also asks for confirmation. Functions such as `WEBSERVICE` can send data over the network, and text inside a workbook could steer the model into writing one. Use Excella with workbooks you trust.

- **Use `/undo` and `/redo` for Excella's changes.** Excella edits Excel through COM, which Ctrl+Z can't reverse. Each change also clears Excel's existing undo history, so finish any Ctrl+Z you need first. Your earlier edits stay in the workbook.
- **Undo and formatting.** `/undo` can remove formatting you added afterwards: conditional formatting on added headers, some chart styling, and styling on a cell that held a very long array formula. Keep a copy of important workbooks.
- **Data goes to Google.** The names of all open workbooks and worksheets are sent to Gemini with every request. Headers, cell values (up to 100 cells per read), formulas and results are sent as the tools use them, and stay in the conversation history for later turns. Close any workbook you want to keep private.
- **Temporary copies.** When a chart gets its own new sheet, Excella briefly saves a copy of the workbook in your temp folder to check that sheet for changes, and again on undo or redo. A crash could leave one behind, in a folder named `excella-fp-*`.
- **LangSmith tracing is off by default.** If your environment turns it on, that data goes to LangSmith too.

## Testing and technology

```powershell
uv run pytest               # offline: no Excel or API key needed
uv run pytest --run-excel   # adds tests against real, hidden Excel instances
```

Offline tests cover the agent graph, overwrite approval, revalidation and tool logic, and CI runs them on Windows for every push to `main`. Live Excel tests and an opt-in Gemini end-to-end test run locally.

**Built with** Python 3.13, LangGraph, LangChain, Gemini, xlwings, Pydantic, Rich, prompt_toolkit and pytest.

## License

[MIT](LICENSE)
