"""Terminal presentation for the Excella CLI.

Everything here only changes what is *shown*. Workbook data passes through
``clean`` on its way to the screen; the values the tools validate, compare
and write are never touched.
"""

import logging
import re
import threading
import unicodedata
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import date, datetime, time
from typing import Any
from uuid import UUID

from langchain_core.callbacks import BaseCallbackHandler
from markdown_it import MarkdownIt
from rich.console import Console
from rich.markdown import Heading, Markdown
from rich.padding import Padding
from rich.rule import Rule
from rich.status import Status
from rich.text import Text
from rich.theme import Theme

from excella.banner import LOGO_GREEN, is_modern_terminal
from excella.tools.aggregations import column_letter

# One Excel green, taken from the logo, used for every accent.
ACCENT = "#{:02X}{:02X}{:02X}".format(*LOGO_GREEN)

THEME = Theme({
    "label": f"bold {ACCENT}",
    "accent": ACCENT,
    "muted": "dim",
    "heading": "bold",
    "warning": "yellow",
    "error": "bold red",
    "markdown.h1": f"bold {ACCENT}",
    "markdown.h2": f"bold {ACCENT}",
    "markdown.h3": "bold",
    "markdown.item.bullet": ACCENT,
    "markdown.item.number": ACCENT,
    "markdown.code": ACCENT,
    "markdown.table.border": ACCENT,
    "markdown.table.header": "bold",
    "markdown.link": "underline",
    "markdown.link_url": "underline dim",
})

# Workbook text must never be interpreted as Rich markup or emoji codes,
# so both are off for every print.
console = Console(theme=THEME, markup=False, emoji=False, highlight=False)


# -- sanitising --------------------------------------------------------------

# Characters that can reorder or hide text without being "control" characters.
_INVISIBLE_CONTROLS = frozenset(
    "\u061c\u200e\u200f\u2028\u2029\u202a\u202b\u202c\u202d\u202e"
    "\u2066\u2067\u2068\u2069"
)


def clean(value: object, *, multiline: bool = False) -> str:
    """Make untrusted text safe to print.

    Control characters (including ANSI escapes and bidirectional overrides)
    are shown as visible escapes such as ``\\x1b``. With ``multiline``,
    line breaks and tabs are kept.
    """

    text = str(value)

    if multiline:
        text = text.replace("\r\n", "\n").expandtabs(4)

    out = []

    for char in text:
        if multiline and char == "\n":
            out.append(char)
        elif (
            unicodedata.category(char) in ("Cc", "Cs")
            or char in _INVISIBLE_CONTROLS
        ):
            out.append(char.encode("unicode_escape").decode("ascii"))
        else:
            out.append(char)

    return "".join(out)


# -- assistant responses -----------------------------------------------------

_CODE = re.compile(r"(```.*?```|``.*?``|`[^`\n]*`)", re.DOTALL)
# A "*" between two operands is multiplication, not emphasis.
_MULTIPLY = re.compile(r"(?<=[\w)\]$])\*(?=[\w($])")


class _LeftHeading(Heading):
    LEVEL_ALIGN = {**Heading.LEVEL_ALIGN, "h1": "left"}


class _SafeMarkdown(Markdown):
    """Markdown that never silently drops or rewrites spreadsheet text."""

    elements = {**Markdown.elements, "heading_open": _LeftHeading}

    def __init__(self, markup: str) -> None:
        parts = _CODE.split(markup)
        parts[0::2] = [_MULTIPLY.sub(r"\\*", part) for part in parts[0::2]]
        markup = "".join(parts)

        # hyperlinks=False shows each URL instead of hiding it behind text.
        super().__init__(markup, hyperlinks=False)

        # With HTML enabled (the default), text like "<Total>" is discarded.
        parser = MarkdownIt("commonmark", {"html": False})
        self.parsed = parser.enable(["strikethrough", "table"]).parse(markup)


def print_response(text: str) -> None:
    body = clean(text, multiline=True).strip() or "(empty response)"

    console.print()
    console.print(Text("Excella:", style="label"))
    console.print(Padding(_SafeMarkdown(body), (0, 0, 0, 2)))


def print_elapsed(seconds: float) -> None:
    console.print(Text(f"  {seconds:.1f}s", style="muted"))


def print_notice(message: str) -> None:
    console.print(Text(f"  {clean(message)}", style="muted"))


def print_warning(message: str) -> None:
    console.print()
    console.print(Text(f"! {clean(message)}", style="warning"))


def print_error(message: str, *hints: str) -> None:
    console.print()
    console.print(Text(f"[error] {clean(message)}", style="error"), soft_wrap=True)

    for hint in hints:
        console.print(Text(f"  {hint}", style="muted"))


def print_diagnostic(text: str, *, heading: bool = False) -> None:
    console.print(
        Text(clean(text, multiline=True), style="accent" if heading else "muted"),
        soft_wrap=True,
    )


class _DiagnosticHandler(logging.Handler):
    def emit(self, record: logging.LogRecord) -> None:
        print_diagnostic(f"[debug] {record.name}: {record.getMessage()}")


def configure_logging(debug: bool) -> None:
    """Show Excella's debug log records only in --debug mode."""

    logger = logging.getLogger("excella")

    for handler in list(logger.handlers):
        if isinstance(handler, _DiagnosticHandler):
            logger.removeHandler(handler)

    logger.setLevel(logging.DEBUG if debug else logging.WARNING)

    if debug:
        logger.addHandler(_DiagnosticHandler())


# -- approval requests -------------------------------------------------------

def _line(text: str = "", *, style: str = "", exact: bool = False) -> None:
    """Print one indented approval line.

    ``exact`` leaves wrapping to the terminal, so formulas and cell content
    are never broken by inserted line breaks.
    """

    if exact or not text:
        console.print(Text(f"  {text}" if text else "", style=style), soft_wrap=True)
    else:
        # Padding keeps the indent on wrapped continuation lines.
        console.print(Padding(Text(text, style=style), (0, 0, 0, 2), expand=False))


def _field(label: str, value: object) -> None:
    row = Text(f"  {label + ':':<13}", style="muted")
    row.append(clean(value))
    console.print(row, soft_wrap=True)


def _content(title: str, value: object, formula: object = None) -> None:
    """Show cell content, saying whether it is a formula or a plain value."""

    is_formula = isinstance(formula, str) and formula.startswith("=")

    if is_formula:
        kind, shown = "formula", clean(formula)
    elif value is None and formula:
        # An error constant such as #N/A reads as an empty value.
        kind, shown = "value: error", clean(formula)
    elif value is None:
        kind, shown = "empty", "(empty)"
    elif isinstance(value, bool):
        kind, shown = "value: boolean", "TRUE" if value else "FALSE"
    elif isinstance(value, (int, float)):
        whole = isinstance(value, float) and value.is_integer() and abs(value) < 1e15
        kind, shown = "value: number", str(int(value) if whole else value)
    elif isinstance(value, (date, time, datetime)):
        kind, shown = "value: date/time", value.isoformat()
    else:
        # Quoted so trailing spaces and number-like text stay visible.
        kind, shown = "value: text", f'"{clean(value)}"'

    _line(f"{title} ({kind})", style="heading")
    _line(f"  {shown}", exact=True)

    if is_formula and value is not None and value != formula:
        _line(f"  Current result: {clean(value)}", style="muted", exact=True)


def _overwrite_details(request: dict) -> None:
    _field("Workbook", request["workbook_id"])
    _field("Worksheet", request["sheet_name"])
    _field("Cell", request["address"])

    proposed = request["proposed_value"]

    _line()
    _content(
        "Existing content",
        request["existing_value"],
        request["existing_formula"],
    )
    _content("Proposed content", proposed, proposed)

    _line()
    _line("The existing content will be replaced.", style="warning")


def _chart_details(request: dict) -> None:
    _field("Workbook", request["workbook_id"])
    _field("Source", request["source_sheet"])
    _field("Destination", request["destination_sheet"])
    _field("Placement", request["address"])
    _field("Type", request["chart_type"])
    _field("Title", request["chart_title"])

    start = request["start_row"]
    end = request["end_row"]
    category = column_letter(request["category_column"])

    _line()
    _line(
        f"Categories: {clean(request['category'])} "
        f"({category}{start}:{category}{end}, "
        f"{request['point_count']} rows)",
        exact=True,
    )
    _line(f"  First: {clean(request['first_category'])}", exact=True)
    _line(f"  Last:  {clean(request['last_category'])}", exact=True)
    _line(
        "Every row in this range is charted as-is. Check that the first "
        "and last rows are data, not headers or totals.",
        style="warning",
    )

    _line()
    _line("Series:", style="heading")

    for header, index in zip(request["series"], request["series_columns"]):
        column = column_letter(index)
        _line(f"  {clean(header)} ({column}{start}:{column}{end})", exact=True)

    _line()

    if request["will_create_sheet"]:
        _line("A new worksheet will be created.")
        _line("The worksheet may remain if chart creation fails.", style="warning")

    _line("Existing cell values will not be overwritten.")
    _line("The chart will remain linked to its source data.")


def _column_fill_details(request: dict) -> None:
    _field("Workbook", request["workbook_id"])
    _field("Worksheet", request["sheet_name"])
    _field("Range", request["address"])
    _field("Cells", request["cell_count"])
    _field("Overwrite", "No")

    sources = request.get("sources")

    if sources:
        def described(column: dict) -> str:
            return (
                f'{column["header"]} '
                f'({column["sheet_name"]}, column {column["column"]})'
            )

        _line()
        _field("Key column", described(sources["key"]))
        _field("Matched to", described(sources["match"]))

        for column in sources["returns"]:
            _field("Returns", described(column))

    _line()
    _line("Proposed columns:", style="heading")

    for header, formula in zip(request["headers"], request["formulas"]):
        _line(f"  {clean(header)}", exact=True)
        _line(f"    {clean(formula)}", style="accent", exact=True)

    _line()
    _line("Existing cells will not be overwritten.")
    _line("New data cells will use General number formatting.")
    _line("New headers inherit adjacent formatting using the clipboard.")
    _line("New columns will be auto-fitted.")


_APPROVALS = {
    "overwrite_approval": ("Overwrite a cell", _overwrite_details),
    "chart_creation_approval": ("Create native Excel chart", _chart_details),
    "column_range_fill_approval": ("Append formula columns", _column_fill_details),
}


def print_approval_request(request: dict) -> None:
    """Display the proposed Excel modification."""

    title, details = _APPROVALS.get(str(request.get("type")), (None, None))

    # Rich's untitled rule has no ASCII fallback of its own.
    rule = "-" if console.options.ascii_only else "─"

    console.print()
    console.print(Rule(
        Text(f"Approval required: {title or 'Excel change'}", style="label"),
        characters=rule,
        style="accent",
        align="left",
    ))

    if details is None:
        for key, value in request.items():
            _field(clean(key), value)
    else:
        details(request)

    console.print(Rule(characters=rule, style="accent"))


# -- activity spinner --------------------------------------------------------

_TOOL_MESSAGES = {
    "search_columns": "Looking through the workbook…",
    "read_cells": "Reading cells…",
    "plan_column_aggregation": "Checking the columns…",
    "execute_calculation": "Calculating…",
    "plan_lookup": "Checking the lookup…",
    "execute_lookup": "Getting your answer…",
    "create_chart": "Preparing your chart…",
    "write_cell": "Preparing your change…",
    "add_lookup_columns": "Preparing your new columns…",
}

_APPROVED_MESSAGES = {
    "create_chart": "Creating your chart…",
    "write_cell": "Applying your change…",
    "add_lookup_columns": "Adding your columns…",
}


class Activity(BaseCallbackHandler):
    """A spinner whose message follows the real execution stage.

    The messages come from LangChain callbacks (model and tool starts), so
    they cost no extra model calls. Rich animates the spinner on a thread
    that only writes to the terminal; it never touches Excel.
    """

    def __init__(self, *, enabled: bool = True) -> None:
        self.enabled = (
            enabled and console.is_terminal and not console.is_dumb_terminal
        )
        self.message = "Thinking…"
        self._status: Status | None = None
        self._approved: bool | None = None
        self._tools: set[UUID] = set()
        self._used_tools = False
        self._lock = threading.RLock()

    def resume(self, approved: bool) -> None:
        """Set the message shown while an approval decision is applied."""

        self._approved = approved
        self.message = "Applying your change…" if approved else "Cancelling…"

    @contextmanager
    def running(self) -> Iterator[None]:
        """Show the spinner; always cleared on exit, including Ctrl+C."""

        self.start()

        try:
            yield
        finally:
            self.stop()

    def start(self) -> None:
        with self._lock:
            if not self.enabled or self._status is not None:
                return

            self._status = console.status(
                Text(self.message, style="muted"),
                # Older consoles lack the braille glyphs used by "dots".
                spinner="dots" if is_modern_terminal() else "line",
                spinner_style="accent",
            )
            self._status.start()

    def stop(self) -> None:
        with self._lock:
            if self._status is not None:
                status, self._status = self._status, None
                status.stop()

    def _show(self, message: str) -> None:
        with self._lock:
            self.message = message

            if self._status is not None:
                self._status.update(Text(message, style="muted"))

    def on_chat_model_start(self, serialized: Any, messages: Any, **kwargs: Any) -> None:
        self._show("Getting your answer…" if self._used_tools else "Thinking…")

    def on_tool_start(
        self, serialized: Any, input_str: str, *, run_id: UUID, **kwargs: Any
    ) -> None:
        with self._lock:
            nested = bool(self._tools)
            self._tools.add(run_id)

        # A tool called by another tool keeps the outer tool's message.
        if nested:
            return

        name = (serialized or {}).get("name") or kwargs.get("name") or ""
        approved, self._approved = self._approved, None
        self._used_tools = True

        if approved is False:
            self._show("Cancelling…")
            return

        messages = _APPROVED_MESSAGES if approved else {}
        self._show(messages.get(name) or _TOOL_MESSAGES.get(name, "Working…"))

    def on_tool_end(self, output: Any, *, run_id: UUID, **kwargs: Any) -> None:
        with self._lock:
            self._tools.discard(run_id)

    def on_tool_error(self, error: BaseException, *, run_id: UUID, **kwargs: Any) -> None:
        with self._lock:
            self._tools.discard(run_id)
