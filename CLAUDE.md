# Excella — working notes for Claude

An agentic AI coworker for live Microsoft Excel sessions. See `README.md`
for the pitch and `PLAN.md` for the current phase and schedule — **read
`PLAN.md` first in any new session** to know what's done and what's next.

## Who's building this

Learning agentic AI (LangChain/LangGraph/MCP) from scratch while building a
portfolio project. Teaching mode: **explain the concept, write the code,
walk through it line by line, verify by running it, then the user commits
it themselves.** Don't skip the explanation to move faster — retention is
the point, not just a working feature. Deadlines: Milestone 1 (working
end-to-end agent) Fri 11 Dec 2026; ship (README, demo, evals, MCP, polish)
Fri 18 Dec 2026.

## Architecture rules — do not violate these

1. **Safety lives in one shared layer, never per-operation.** Every
   mutating operation produces a `ChangeSet` (a list of `CellChange`
   before/after snapshots) instead of writing directly. One `apply()`
   function owns conflict detection, writing, post-verification, and
   journaling. If you're about to write per-tool overwrite logic, stop —
   that logic already exists or belongs in the shared layer.
2. **No `overwrite_allowed`-style boolean passed from the LLM to a tool.**
   The model must never grant its own write permission. Destructive
   `ChangeSet`s go through `langgraph.types.interrupt()` for human
   approval, showing a rendered diff.
3. **No direct `xlwings` calls inside tools or agent code.** Everything
   goes through the `SheetBackend` protocol (`src/excella/backend.py`),
   so the engine is testable with `FakeBackend` in CI without a live
   Excel instance. `XlwingsBackend` is the only module allowed to import
   `xlwings`.
4. **No regex-based formula parsing to infer "this already exists."**
   Prefer: Excel ListObject (Table) ranges > `CurrentRegion` /
   contiguous-range detection > asking the user. Idempotency is checked
   via a session-scoped journal of what *this agent* wrote, not by
   pattern-matching formula text.
5. **Results/changes are typed per-change, not per-operation.** Don't add
   an `operation: Literal["SUM", "AVERAGE", "COUNT"]`-style field to a
   shared result schema — new operations (XLOOKUP, charts, audits) must
   not require widening an existing enum.
6. **Every "never do X" rule here should eventually be enforced in code,
   not just in a system prompt.** If the agent's system prompt is
   growing a long numbered list of behavioral rules, that's a sign logic
   needs to move into the engine.

## Flagship feature

`audit_workbook` (investigate inconsistent formulas, broken ranges, error
chains, mismatched totals) is the headline capability — not aggregation.
Aggregation is the "hello world" op that proves the ChangeSet pipeline
works; it is not the demo.

## Stack

Python 3.13, `uv` for deps, xlwings (COM, Windows-only, live Excel),
LangChain 1.x / LangGraph 1.x (current API: `create_agent`, `ToolRuntime`,
middleware, `interrupt()` — not the deprecated `AgentExecutor`/`LLMChain`
APIs), Gemini as the dev-time model, Pydantic v2 for all schemas, pytest +
ruff + mypy + GitHub Actions for CI, FastMCP for the MCP server (Phase 5).

## Repo layout

```
src/excella/
  schemas.py      # Pydantic models — being rewritten around ChangeSet
  backend.py       # SheetBackend protocol + XlwingsBackend + FakeBackend (Phase 1)
  excel.py          # discovery/inspection — stays backend-agnostic
  operations.py    # LEGACY aggregation engine — reference only, being replaced
  changeset.py      # ChangeSet / CellChange / ChangeJournal (Phase 1)
  tools.py          # LangChain tool wrappers (Phase 3)
  agent.py          # LangGraph agent construction (Phase 2-3)
notebooks/spikes/   # retired exploration notebooks — do not import from these
test_files/          # fixture workbooks for live + offline tests
```

## Conventions

- Commit after every completed phase step, not in one big dump. Git
  history is meant to show the "spike → learn → rewrite" story.
- `.env` is gitignored; `.env.example` documents the variable names only.
- Prefer small, reviewable diffs — this is a learning project, large
  generated dumps defeat the point.
