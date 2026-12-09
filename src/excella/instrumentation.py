"""Local latency instrumentation for agent runs (no external services).

Attach ``TimingCallbackHandler`` through LangChain's callback config:

    timing = TimingCallbackHandler()
    graph.invoke(inputs, config={"callbacks": [timing], ...})
    print(timing.format_summary(total_seconds))

It records wall-clock time and token usage for each model call and wall-clock
time for each tool call. Whatever remains of a turn's total time is reported
as overhead: mostly the Excel environment scan in the agent node, prompt
construction and graph bookkeeping.

Agent-requested vs internal tool calls: some tools call other tools (for
example ``execute_lookup`` re-runs ``plan_lookup`` to revalidate the source).
Callbacks propagate into those nested calls, so they are recorded too, but
marked ``internal``. Internal calls are reported separately and their time is
*not* added to tool time, because it is already inside the parent's duration.
"""

import threading
from dataclasses import dataclass, field
from time import perf_counter
from typing import Any
from uuid import UUID

from langchain_core.callbacks import BaseCallbackHandler
from langchain_core.outputs import LLMResult


@dataclass
class TimingEvent:
    """One timed model or tool call."""

    kind: str  # "model" or "tool"
    name: str
    seconds: float
    internal: bool = False  # tool called from inside another tool
    error: str | None = None
    input_tokens: int | None = None
    output_tokens: int | None = None
    reasoning_tokens: int | None = None


@dataclass
class TimingSummary:
    """Aggregated timings for one user turn."""

    total_seconds: float
    model_calls: int
    model_seconds: float
    tool_calls: int  # agent-requested (top-level) tool calls only
    tool_seconds: float  # top-level tool time; nested time is inside it
    internal_tool_calls: int
    overhead_seconds: float
    input_tokens: int
    output_tokens: int
    reasoning_tokens: int
    tool_names: list[str] = field(default_factory=list)


class TimingCallbackHandler(BaseCallbackHandler):
    """Collect per-call timings for model and tool runs."""

    def __init__(self) -> None:
        self.events: list[TimingEvent] = []
        self._starts: dict[UUID, tuple[float, str, bool]] = {}
        self._parents: dict[UUID, UUID | None] = {}
        self._tool_runs: set[UUID] = set()
        self._lock = threading.Lock()

    def reset(self) -> None:
        with self._lock:
            self.events.clear()
            self._starts.clear()
            self._parents.clear()
            self._tool_runs.clear()

    # -- run ancestry ------------------------------------------------------

    def _remember(self, run_id: UUID, parent_run_id: UUID | None) -> None:
        self._parents[run_id] = parent_run_id

    def _inside_tool(self, parent_run_id: UUID | None) -> bool:
        """True if any ancestor run is a tool run."""

        seen: set[UUID] = set()
        current = parent_run_id

        while current is not None and current not in seen:
            if current in self._tool_runs:
                return True
            seen.add(current)
            current = self._parents.get(current)

        return False

    def on_chain_start(
        self,
        serialized: dict[str, Any] | None,
        inputs: Any,
        *,
        run_id: UUID,
        parent_run_id: UUID | None = None,
        **kwargs: Any,
    ) -> None:
        # Graph nodes and runnables: only needed to walk ancestry.
        with self._lock:
            self._remember(run_id, parent_run_id)

    # -- model calls -------------------------------------------------------

    def on_chat_model_start(
        self,
        serialized: dict[str, Any] | None,
        messages: list[list[Any]],
        *,
        run_id: UUID,
        parent_run_id: UUID | None = None,
        **kwargs: Any,
    ) -> None:
        name = (serialized or {}).get("name") or "chat_model"
        with self._lock:
            self._remember(run_id, parent_run_id)
            self._starts[run_id] = (perf_counter(), name, False)

    def on_llm_start(
        self,
        serialized: dict[str, Any] | None,
        prompts: list[str],
        *,
        run_id: UUID,
        parent_run_id: UUID | None = None,
        **kwargs: Any,
    ) -> None:
        name = (serialized or {}).get("name") or "llm"
        with self._lock:
            self._remember(run_id, parent_run_id)
            self._starts.setdefault(run_id, (perf_counter(), name, False))

    def on_llm_end(self, response: LLMResult, *, run_id: UUID, **kwargs: Any) -> None:
        usage: dict[str, Any] = {}

        try:
            message = getattr(response.generations[0][0], "message", None)
            usage = getattr(message, "usage_metadata", None) or {}
        except IndexError:
            pass

        details = usage.get("output_token_details") or {}

        self._finish(
            run_id,
            "model",
            input_tokens=usage.get("input_tokens"),
            output_tokens=usage.get("output_tokens"),
            reasoning_tokens=details.get("reasoning"),
        )

    def on_llm_error(self, error: BaseException, *, run_id: UUID, **kwargs: Any) -> None:
        self._finish(run_id, "model", error=type(error).__name__)

    # -- tool calls --------------------------------------------------------

    def on_tool_start(
        self,
        serialized: dict[str, Any] | None,
        input_str: str,
        *,
        run_id: UUID,
        parent_run_id: UUID | None = None,
        **kwargs: Any,
    ) -> None:
        name = (serialized or {}).get("name") or kwargs.get("name") or "tool"
        with self._lock:
            internal = self._inside_tool(parent_run_id)
            self._remember(run_id, parent_run_id)
            self._tool_runs.add(run_id)
            self._starts[run_id] = (perf_counter(), name, internal)

    def on_tool_end(self, output: Any, *, run_id: UUID, **kwargs: Any) -> None:
        self._finish(run_id, "tool")

    def on_tool_error(self, error: BaseException, *, run_id: UUID, **kwargs: Any) -> None:
        self._finish(run_id, "tool", error=type(error).__name__)

    # -- reporting ---------------------------------------------------------

    def _finish(self, run_id: UUID, kind: str, **details: Any) -> None:
        with self._lock:
            started = self._starts.pop(run_id, None)

            if started is None:
                return

            start, name, internal = started
            self.events.append(TimingEvent(
                kind=kind,
                name=name,
                seconds=perf_counter() - start,
                internal=internal,
                **details,
            ))

    def summary(self, total_seconds: float) -> TimingSummary:
        """Aggregate the recorded events for a turn of known duration."""

        models = [e for e in self.events if e.kind == "model"]
        tools = [e for e in self.events if e.kind == "tool" and not e.internal]
        internal = [e for e in self.events if e.kind == "tool" and e.internal]

        model_seconds = sum(e.seconds for e in models)
        tool_seconds = sum(e.seconds for e in tools)

        return TimingSummary(
            total_seconds=total_seconds,
            model_calls=len(models),
            model_seconds=model_seconds,
            tool_calls=len(tools),
            tool_seconds=tool_seconds,
            internal_tool_calls=len(internal),
            overhead_seconds=max(0.0, total_seconds - model_seconds - tool_seconds),
            input_tokens=sum(e.input_tokens or 0 for e in models),
            output_tokens=sum(e.output_tokens or 0 for e in models),
            reasoning_tokens=sum(e.reasoning_tokens or 0 for e in models),
            tool_names=[e.name for e in tools],
        )

    def format_summary(self, total_seconds: float) -> str:
        """One-line human-readable summary plus per-call detail lines."""

        s = self.summary(total_seconds)
        lines = [
            f"[timing] total {s.total_seconds:.2f}s | "
            f"model {s.model_seconds:.2f}s ({s.model_calls} calls) | "
            f"tools {s.tool_seconds:.2f}s ({s.tool_calls} calls"
            + (f", +{s.internal_tool_calls} internal" if s.internal_tool_calls else "")
            + f") | overhead {s.overhead_seconds:.2f}s | "
            f"tokens in {s.input_tokens} out {s.output_tokens} "
            f"reasoning {s.reasoning_tokens}"
        ]

        for event in self.events:
            label = f"{event.kind}*" if event.internal else event.kind
            suffix = f" ERROR {event.error}" if event.error else ""
            lines.append(f"  - {label:<6} {event.name:<26} {event.seconds:6.2f}s{suffix}")

        if s.internal_tool_calls:
            lines.append("  (* internal: called from inside another tool; time not double-counted)")

        return "\n".join(lines)
