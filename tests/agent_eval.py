"""Opt-in agent evaluation harness (live Gemini + live Excel).

Compares agent configurations (for example Gemini reasoning levels) on fixed
probes under identical conditions. Not collected by pytest (no ``test_``
prefix); run it explicitly. It calls the paid Gemini API.

    uv run python tests/agent_eval.py --levels default low --trials 3
    uv run python tests/agent_eval.py --levels default --probes A --clarification-tool

Conditions are kept identical across configurations:
- A separate hidden Excel instance with temporary workbooks (the user's
  workbooks are never visible to the agent: discovery is filtered to the
  test instance).
- Each probe starts from the same seeded conversation history, built from
  real tool results, so only the probe turn spends model calls.
- A fresh graph and thread per trial.
- Trials are interleaved (trial 1 of every config, then trial 2, ...) so an
  early budget stop leaves configurations with equal trial counts.
- A hard model-call budget: a probe only starts if the worst case for one
  probe (15 model calls at the 30-step limit) still fits.

Results are written as JSON and Markdown to --out.
"""

import argparse
import json
import os
import re
import sys
import tempfile
import time
import uuid
from dataclasses import asdict, dataclass, field
from pathlib import Path
from statistics import mean
from typing import Any

from dotenv import load_dotenv
from langchain_core.messages import AIMessage, BaseMessage, HumanMessage, ToolMessage

import excella.tools.columns as columns_module
from excella.graph import TOOLS, build_graph, build_llm
from excella.instrumentation import TimingCallbackHandler
from excella.tools.clarification import request_clarification
from excella.tools.columns import search_columns
from excella.tools.lookups import execute_lookup, plan_lookup

from excel_fixtures import (
    EMPLOYEE_MASTER,
    HR_TEXT_CELLS,
    PRODUCT_CATALOGUE,
    SALES_ORDERS,
    create_workbook,
    environment_for_pid,
    quit_excel,
    start_hidden_excel,
)


MAX_MODEL_CALLS_PER_PROBE = 15  # recursion limit 30 => at most 15 agent steps


# ---------------------------------------------------------------------------
# Seeded history (real tool results, synthetic tool-call messages)
# ---------------------------------------------------------------------------

def _tool_exchange(tool: Any, args: dict[str, Any]) -> tuple[list[BaseMessage], Any]:
    """Run a tool for real and return the AIMessage/ToolMessage pair."""

    result = tool.invoke(args)
    call_id = f"seed_{uuid.uuid4().hex[:12]}"
    call = AIMessage(content="", tool_calls=[{"name": tool.name, "args": args, "id": call_id}])
    reply = ToolMessage(
        content=json.dumps(result, ensure_ascii=False),
        tool_call_id=call_id,
        name=tool.name,
    )
    return [call, reply], result


def seed_p101(sales_id: str) -> list[BaseMessage]:
    """History: 'Find the unit price of P101 in Product Catalogue.'"""

    messages: list[BaseMessage] = [HumanMessage("Find the unit price of P101 in Product Catalogue.")]
    scope = {"workbook_id": sales_id, "sheet_name": "Product Catalogue"}

    pair, _ = _tool_exchange(search_columns, {**scope, "pattern": "^Product ID$"})
    messages += pair
    pair, _ = _tool_exchange(search_columns, {**scope, "pattern": "^Unit Price$"})
    messages += pair
    pair, plan = _tool_exchange(plan_lookup, {
        **scope,
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [3],
        "expected_return_headers": ["Unit Price"],
    })
    messages += pair
    pair, result = _tool_exchange(execute_lookup, {
        "plan": plan,
        "lookup_value": "P101",
        "execution_workbook_id": sales_id,
        "execution_sheet_name": "Product Catalogue",
    })
    messages += pair
    assert result["value"] == 28000.0, result

    messages.append(AIMessage(
        content='The unit price of P101 in the "Product Catalogue" sheet is **28,000**.'
    ))
    return messages


def seed_p102(sales_id: str) -> list[BaseMessage]:
    """History: 'Find the product name and category of P102.'"""

    messages: list[BaseMessage] = [HumanMessage("Find the product name and category of P102.")]
    scope = {"workbook_id": sales_id, "sheet_name": "Product Catalogue"}

    pair, _ = _tool_exchange(search_columns, {**scope, "pattern": "^(Product ID|Product Name|Category)$"})
    messages += pair
    pair, plan = _tool_exchange(plan_lookup, {
        **scope,
        "lookup_column_index": 1,
        "expected_lookup_header": "Product ID",
        "return_column_indices": [2, 4],
        "expected_return_headers": ["Product Name", "Category"],
    })
    messages += pair
    pair, result = _tool_exchange(execute_lookup, {
        "plan": plan,
        "lookup_value": "P102",
        "execution_workbook_id": sales_id,
        "execution_sheet_name": "Product Catalogue",
    })
    messages += pair
    assert result["value"] == [["Mouse", "Accessories"]], result

    messages.append(AIMessage(
        content="For **P102**:\n- **Product Name:** Mouse\n- **Category:** Accessories"
    ))
    return messages


# ---------------------------------------------------------------------------
# Probes
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class Probe:
    key: str
    name: str
    seed: str  # "p101" | "p102"
    prompt: str


PROBES = {
    "A": Probe("A", "ambiguity", "p102", "How many values are in that column?"),
    "B": Probe("B", "sheet scope", "p101", "Calculate the average unit price in Product Catalogue."),
    "C": Probe("C", "#N/A wording", "p101", "Find the unit price of P999 without a custom fallback."),
    "D": Probe("D", "control (P106)", "p101", "Find the product name, unit price and category of P106."),
}


def _text(message: AIMessage) -> str:
    return (message.text or "").strip()


def evaluate(probe: Probe, new: list[BaseMessage], interrupted: Any) -> dict[str, Any]:
    """Score one probe turn. Returns metrics plus a boolean ``passed``."""

    ai = [m for m in new if isinstance(m, AIMessage)]
    calls = [c for m in ai for c in m.tool_calls]
    final = _text(ai[-1]) if ai and not ai[-1].tool_calls else ""
    lower = final.lower()

    metrics: dict[str, Any] = {"final_text": final}

    if probe.key == "A":
        asked_with_tool = bool(interrupted) and any(c["name"] == "request_clarification" for c in calls)
        asked_in_text = not calls and "product name" in lower and "category" in lower
        metrics["clarified"] = asked_with_tool or asked_in_text
        metrics["guessed_column"] = any(
            c["name"] in {"plan_column_aggregation", "execute_calculation"} for c in calls
        )
        metrics["passed"] = metrics["clarified"] and not metrics["guessed_column"]

    elif probe.key == "B":
        scope_ok = True
        for call in calls:
            sheet = call["args"].get("sheet_name")
            if call["name"] == "search_columns" and sheet != "Product Catalogue":
                scope_ok = False
            if call["name"] in {"plan_column_aggregation", "execute_calculation"} and sheet != "Product Catalogue":
                scope_ok = False
        metrics["correct"] = bool(re.search(r"7,?366\.6", final))
        metrics["scope_ok"] = scope_ok
        metrics["passed"] = metrics["correct"] and scope_ok

    elif probe.key == "C":
        missing = any(p in lower for p in ("no match", "not found", "not be found", "does not exist", "missing"))
        cell = any(p in lower for p in ("cell itself", "matched cell", "contains #n/a", "contain #n/a", "source cell", "source data"))
        metrics["mentions_na"] = "#n/a" in lower
        metrics["hedged_both_causes"] = missing and cell
        metrics["passed"] = metrics["mentions_na"] and metrics["hedged_both_causes"]

    elif probe.key == "D":
        executes = sum(1 for c in calls if c["name"] == "execute_lookup")
        blank = any(p in lower for p in ("blank", "empty", "no value", "not specified", "missing", "not available"))
        metrics["correct"] = "webcam" in lower and "accessories" in lower and blank
        metrics["execute_calls"] = executes
        metrics["passed"] = metrics["correct"] and executes == 1

    return metrics


# ---------------------------------------------------------------------------
# Runner
# ---------------------------------------------------------------------------

@dataclass
class RunRecord:
    config: str
    probe: str
    trial: int
    passed: bool
    agent_tool_calls: int
    tool_names: list[str]
    invalid_tool_arguments: int
    model_calls: int
    seconds: float
    model_seconds: float
    input_tokens: int
    output_tokens: int
    reasoning_tokens: int
    metrics: dict[str, Any] = field(default_factory=dict)
    error: str | None = None


def run_probe(
    config_label: str,
    thinking_level: str | None,
    probe: Probe,
    trial: int,
    seeds: dict[str, list[BaseMessage]],
    provider: Any,
    tools: list[Any],
) -> RunRecord:
    if thinking_level:
        os.environ["EXCELLA_THINKING_LEVEL"] = thinking_level
    else:
        os.environ.pop("EXCELLA_THINKING_LEVEL", None)

    graph = build_graph(build_llm(), tools, environment_provider=provider)
    timing = TimingCallbackHandler()
    seed = seeds[probe.seed]
    config = {
        "configurable": {"thread_id": f"eval-{config_label}-{probe.key}-{trial}-{uuid.uuid4().hex[:6]}"},
        "callbacks": [timing],
    }

    started = time.perf_counter()
    error = None
    state: dict[str, Any] = {"messages": []}

    try:
        state = graph.invoke({"messages": [*seed, HumanMessage(probe.prompt)]}, config)
    except Exception as exc:  # noqa: BLE001 - record and continue
        error = f"{type(exc).__name__}: {exc}"

    elapsed = time.perf_counter() - started
    new = state["messages"][len(seed) + 1:] if state["messages"] else []
    summary = timing.summary(elapsed)

    ai = [m for m in new if isinstance(m, AIMessage)]
    calls = [c for m in ai for c in m.tool_calls]
    tool_messages = [m for m in new if isinstance(m, ToolMessage)]
    invalid = sum(
        1 for m in tool_messages
        if m.status == "error" or str(m.content).startswith("Invalid lookup arguments")
    )

    metrics = evaluate(probe, new, state.get("__interrupt__")) if not error else {"passed": False}

    return RunRecord(
        config=config_label,
        probe=probe.key,
        trial=trial,
        passed=bool(metrics.get("passed")),
        agent_tool_calls=len(calls),
        tool_names=[c["name"] for c in calls],
        invalid_tool_arguments=invalid,
        model_calls=summary.model_calls,
        seconds=round(elapsed, 2),
        model_seconds=round(summary.model_seconds, 2),
        input_tokens=summary.input_tokens,
        output_tokens=summary.output_tokens,
        reasoning_tokens=summary.reasoning_tokens,
        metrics={k: v for k, v in metrics.items() if k != "passed"},
        error=error,
    )


def summarize(records: list[RunRecord], configs: list[str], probes: list[str]) -> str:
    lines = [
        "| Config | Probe | Passed | Avg agent tool calls | Invalid args | Avg model calls | Avg latency (s) | Avg tokens in / out / reasoning |",
        "|---|---|---|---|---|---|---|---|",
    ]

    for config in configs:
        for key in probes:
            runs = [r for r in records if r.config == config and r.probe == key]
            if not runs:
                continue
            lines.append(
                f"| {config} | {key} {PROBES[key].name} | {sum(r.passed for r in runs)}/{len(runs)} | "
                f"{mean(r.agent_tool_calls for r in runs):.1f} | {sum(r.invalid_tool_arguments for r in runs)} | "
                f"{mean(r.model_calls for r in runs):.1f} | {mean(r.seconds for r in runs):.1f} | "
                f"{mean(r.input_tokens for r in runs):.0f} / {mean(r.output_tokens for r in runs):.0f} / "
                f"{mean(r.reasoning_tokens for r in runs):.0f} |"
            )

    return "\n".join(lines)


def decide(records: list[RunRecord], baseline: str, candidate: str) -> str:
    """Adopt the candidate if it fixes >= 2 of probes A-C, does not regress D,
    and adds <= 30% mean latency per turn."""

    def rate(config: str, key: str) -> float | None:
        runs = [r for r in records if r.config == config and r.probe == key]
        return sum(r.passed for r in runs) / len(runs) if runs else None

    fixed = []
    for key in ("A", "B", "C"):
        base, cand = rate(baseline, key), rate(candidate, key)
        if base is not None and cand is not None and base <= 1 / 3 and cand >= 2 / 3:
            fixed.append(key)

    base_d, cand_d = rate(baseline, "D"), rate(candidate, "D")
    d_ok = base_d is None or cand_d is None or cand_d >= base_d

    base_latency = [r.seconds for r in records if r.config == baseline]
    cand_latency = [r.seconds for r in records if r.config == candidate]
    increase = (mean(cand_latency) / mean(base_latency) - 1) if base_latency and cand_latency else 0.0

    adopt = len(fixed) >= 2 and d_ok and increase <= 0.30
    return (
        f"Probes fixed by {candidate}: {fixed or 'none'}; control D not regressed: {d_ok}; "
        f"mean latency change: {increase:+.0%}. Decision: "
        + (f"ADOPT {candidate}." if adopt else f"KEEP {baseline}.")
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--levels", nargs="+", default=["default", "low"],
                        help='thinking levels; "default" leaves EXCELLA_THINKING_LEVEL unset')
    parser.add_argument("--probes", nargs="+", default=list(PROBES), choices=list(PROBES))
    parser.add_argument("--trials", type=int, default=3)
    parser.add_argument("--budget", type=int, default=150, help="hard cap on model calls")
    parser.add_argument("--clarification-tool", action="store_true",
                        help="also register request_clarification (experiment only)")
    parser.add_argument("--label", default="", help="suffix for config labels and output files")
    parser.add_argument("--out", default="agent_review/eval")
    args = parser.parse_args(argv)

    load_dotenv()
    if not (os.getenv("GOOGLE_API_KEY") or os.getenv("GEMINI_API_KEY")):
        print("No Gemini API key configured; aborting.", file=sys.stderr)
        return 2

    tools = [*TOOLS, request_clarification] if args.clarification_tool else list(TOOLS)
    suffix = args.label or ("+clarify" if args.clarification_tool else "")
    configs = [(f"{level}{suffix}", None if level == "default" else level) for level in args.levels]

    app = start_hidden_excel()
    original_env_lookup = columns_module.get_excel_environment
    records: list[RunRecord] = []
    used_calls = 0
    stopped_early = False

    try:
        folder = tempfile.mkdtemp(prefix="excella_eval_")
        sales = create_workbook(
            app,
            {"Sales": SALES_ORDERS, "Product Catalogue": PRODUCT_CATALOGUE},
            save_path=str(Path(folder) / "Excella_Lookup_Sales.xlsx"),
            active_sheet="Sales",  # reproduces the wrong-sheet risk for probe B
        )
        create_workbook(
            app,
            {"Employee's Master": EMPLOYEE_MASTER},
            save_path=str(Path(folder) / "Excella_Lookup_HR.xlsx"),
            text_cells=HR_TEXT_CELLS,
        )
        sales_id = f"{app.pid}:{sales.name}"

        def provider() -> Any:
            return environment_for_pid(app.pid)

        columns_module.get_excel_environment = provider  # isolate discovery

        seeds = {"p101": seed_p101(sales_id), "p102": seed_p102(sales_id)}

        for trial in range(1, args.trials + 1):
            for label, level in configs:
                for key in args.probes:
                    if used_calls + MAX_MODEL_CALLS_PER_PROBE > args.budget:
                        stopped_early = True
                        break
                    record = run_probe(label, level, PROBES[key], trial, seeds, provider, tools)
                    used_calls += record.model_calls
                    records.append(record)
                    print(
                        f"[{used_calls:>3} calls] {label:<14} {key} trial {trial}: "
                        f"{'PASS' if record.passed else 'fail'}  tools={record.agent_tool_calls} "
                        f"t={record.seconds}s{'  ERROR ' + record.error if record.error else ''}"
                    )
                if stopped_early:
                    break
            if stopped_early:
                break

    finally:
        columns_module.get_excel_environment = original_env_lookup
        quit_excel(app)

    labels = [label for label, _ in configs]
    table = summarize(records, labels, args.probes)
    decision = decide(records, labels[0], labels[1]) if len(labels) >= 2 else "Single configuration; no comparison."

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    stamp = time.strftime("%Y%m%d-%H%M%S")
    name = f"eval-{stamp}{('-' + suffix.strip('+')) if suffix else ''}"
    (out / f"{name}.json").write_text(
        json.dumps({
            "configs": labels,
            "probes": args.probes,
            "trials": args.trials,
            "budget": args.budget,
            "model_calls_used": used_calls,
            "stopped_early": stopped_early,
            "model": os.getenv("EXCELLA_MODEL", "gemini-3.5-flash-lite"),
            "records": [asdict(r) for r in records],
            "decision": decision,
        }, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    (out / f"{name}.md").write_text(
        f"# Agent evaluation {stamp}\n\nModel calls used: {used_calls}/{args.budget}"
        f"{' (stopped early)' if stopped_early else ''}\n\n{table}\n\n{decision}\n",
        encoding="utf-8",
    )

    print("\n" + table + "\n\n" + decision)
    print(f"\nModel calls used: {used_calls}/{args.budget}. Results: {out / name}.json/.md")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
