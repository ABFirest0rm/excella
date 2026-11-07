# Spikes

Exploratory notebooks from before the project had a real architecture.
Kept as a learning log, not as code to import from or build on.

| Notebook | What it explored |
|---|---|
| `00-first-xlwings-exploration.ipynb` | First contact with xlwings: discovering live Excel instances. |
| `01-untitled-exploration.ipynb` | Early workbook/sheet inspection experiments. |
| `02-langchain-harness-v1.ipynb` | First LangChain agent wiring attempt. |
| `03-langchain-harness-v2.ipynb` | LangGraph `create_agent` + `ToolRuntime` + `interrupt`-free tool calling, Gemini model, in-memory checkpointer. First real end-to-end agent loop. |
| `04-modularized-v1.ipynb` | First pass at pulling logic out of notebooks into `src/excella/`. |
| `05-modularized-v2.ipynb` | Exercises `src/excella/operations.py`'s aggregation engine (SUM/AVERAGE/COUNT, idempotency, conflict handling) against a live test workbook. |

**Why these were retired:** the aggregation engine in `04`/`05` hardcodes safety
logic (overwrite checks, trailing-summary detection via regex) per-operation,
which doesn't generalize past SUM/AVERAGE/COUNT. The rewrite in `src/excella/`
replaces this with a shared `ChangeSet` + journal/undo layer. See `PLAN.md`
at the repo root for the current architecture and roadmap.

These notebooks require a live Excel instance on Windows with
`test_files/Excella_Test_Workbook.xlsx` open to run.
