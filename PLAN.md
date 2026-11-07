# Excella — build plan

Learning agentic AI (LangChain/LangGraph/MCP) from zero while building a
real portfolio project. See `CLAUDE.md` for architecture rules.

**Milestone 1 (working end-to-end agent):** Fri 11 Dec 2026
**Hard deadline (shipped):** Fri 18 Dec 2026
**Buffer:** 19–25 Dec — emergencies only. If we're using it, cut scope
from Phase 4–6, don't push the date.

Pace: ~14 hrs/week (weekday evenings + weekend block).

---

## Phase 0 — Hygiene · Sat 7 Nov (today)
- [x] `.env` added to `.gitignore`, `.env.example` added
- [x] Spike notebooks archived to `notebooks/spikes/` with README
- [x] `CLAUDE.md` + `PLAN.md` written
- [x] First real commit

## Phase 1 — Testable foundation · Sun 8 – Fri 13 Nov (~12 hrs)
- [x] `SheetBackend` protocol (`backend.py`) — `SheetHandle`/`WorkbookHandle`/
      `SheetBackend` protocols, no xlwings import
- [x] `FakeBackend` (in-memory, no Excel needed) — `fake_backend.py`
- [x] `XlwingsBackend` (wraps current `excel.py` logic) — `xlwings_backend.py`,
      the only module allowed to `import xlwings`
- [x] `excel.py`'s `inspect_sheet_data()` rewritten against `SheetHandle`
      (no longer takes a raw `xw.Sheet`; no longer imports xlwings)
- [x] pytest set up, first tests against `FakeBackend`
      (`tests/test_backend_inspection.py`, 4 passing, 0.03s, no Excel open)
- [x] ruff + mypy clean on everything new
- [x] GitHub Actions CI (lint + mypy + test on push, runs on ubuntu —
      intentional, see note in `ci.yml`)
- [ ] `ChangeSet` / `CellChange` / `ChangeJournal` + undo
- [ ] Aggregation rewritten to produce a `ChangeSet` instead of writing
      directly; legacy `operations.py` deleted once replaced
      (**currently broken** — `operations.py` still calls
      `inspect_sheet_data()` with a raw `xw.Sheet`, which no longer
      matches its new `SheetHandle` signature; fixed when aggregation
      is rewritten, not before)
- **Checkpoint:** green CI badge on a Windows-COM project. ⏳ not yet
  pushed to GitHub — no remote configured.

## Phase 2 — Agentic fundamentals · Sat 14 – Fri 20 Nov (~14 hrs)
- [ ] Raw tool-calling loop by hand, no framework (~40 lines)
- [ ] `@tool` decorator, `create_agent` basics
- [ ] LangGraph core: state, nodes, edges, checkpointers
- **Checkpoint:** can explain unprompted what a checkpointer is for.

## Phase 3 — The real agent · Sat 21 – Fri 27 Nov (~14 hrs)
- [ ] Tools wrapping the Phase 1 engine (no direct xlwings in tools)
- [ ] `interrupt()`-based approval for destructive ChangeSets, rendered diff
- [ ] System prompt cut from rules-list to ~5 lines; selection logic moved to code
- [ ] `excella` CLI: run request, see diff, approve, `/undo`, `/history`
- **Checkpoint:** request → diff → approve → apply → undo, all working.

## Phase 4 — `audit_workbook` (flagship) · Sat 28 Nov – Fri 4 Dec (~14 hrs)
- [ ] Multi-step investigation: inconsistent formulas, short ranges,
      error chains, totals that don't reconcile
- [ ] Findings as structured, prioritized output
- [ ] Fixes proposed as approved ChangeSets
- [ ] Deliberately-broken demo workbook

## Phase 5 — MCP + evals · Sat 5 – Fri 11 Dec (~14 hrs)
- [ ] FastMCP server wrapping the engine
- [ ] Demo in Claude Desktop
- [ ] LangSmith tracing on
- [ ] ~20-case eval suite with scoring
- 🎯 **Milestone 1 target**

## Phase 6 — Ship · Sat 12 – Fri 18 Dec (~14 hrs)
- [ ] README: pitch, GIF, architecture diagram, limitations
- [ ] 90-second demo video
- [ ] Green-cell "E" logo
- [ ] Final polish pass
- 🎯 **Hard deadline**

---

## Decisions log

- **Keep the existing repo**, don't start fresh — git history should tell
  the "spike → learn → rewrite" story.
- **Flagship feature is `audit_workbook`**, not aggregation. Aggregation
  writing (`=SUM(...)`) is trivial for a human; investigating a messy
  workbook is not.
- **GUI fallback (pywinauto) dropped.** Replaced by Excel-state detection
  (edit mode, modals, protected sheets) — same problem, far less brittle.
- **Model:** Gemini for dev (already wired, cheap). Engine stays
  model-agnostic — swapping to Claude is a one-line change worth noting
  in the README.
