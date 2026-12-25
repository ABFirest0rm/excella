"""Startup banner: the spreadsheet-cell "E" logo plus session details.

The logo is the original 3-column x 12-row cell design. Each terminal line
shows two spreadsheet rows using half-height block characters, so the
design is reproduced exactly in 6 lines:

    ███ ███ ███     rows 1-2   full width
    ███             rows 3-4   first column
    ███ ▄▄▄ ▄▄▄     rows 5-6   first column, then full width
    ███ ▀▀▀ ▀▀▀     rows 7-8   full width, then first column
    ███             rows 9-10  first column
    ███ ███ ███     rows 11-12 full width

Terminals known to draw the finer block glyphs (Windows Terminal, VS Code)
also get a small gap between vertically stacked cells. The legacy console's
default font lacks those glyphs, so it keeps the solid logo.

Colour uses ANSI escape codes, enabled on Windows consoles
when possible, and is skipped when NO_COLOR is set or output is not a
terminal. Consoles that cannot encode the block characters get an ASCII
version.
"""

import os
import sys
from dataclasses import dataclass
from typing import TextIO

from rich.console import detect_legacy_windows

# The original logo: 1 = green cell. 12 rows x 3 columns.
LOGO_CELLS = [
    "111", "111",
    "100", "100", "100",
    "111", "111",
    "100", "100", "100",
    "111", "111",
]

CELL_WIDTH = 3  # characters per spreadsheet cell
CELL_GAP = " "  # the gap between cells suggests gridlines

# Excel's default "Green, Accent 6" theme colour, as used in the original
# logo image.
LOGO_GREEN = (78, 167, 46)

RESET = "\033[0m"
BOLD = "\033[1m"
DIM = "\033[2m"


@dataclass(frozen=True)
class BannerInfo:
    version: str
    model: str
    thinking_level: str | None  # None means the model's own default
    workbook_count: int | None  # None means Excel could not be queried
    excel_open: bool | None = None  # visible window; only used when there are no workbooks


def logo_lines(*, unicode: bool = True, gaps: bool = False) -> list[str]:
    """Render the logo, two spreadsheet rows per line."""

    if unicode and gaps:
        # Lower 6/8 and 3/8 blocks leave a sliver of space above each cell.
        glyphs = {(True, True): "▆", (True, False): "▀", (False, True): "▃", (False, False): " "}
    elif unicode:
        glyphs = {(True, True): "█", (True, False): "▀", (False, True): "▄", (False, False): " "}
    else:
        glyphs = {(True, True): "#", (True, False): "#", (False, True): "#", (False, False): " "}

    lines = []

    for top_row, bottom_row in zip(LOGO_CELLS[0::2], LOGO_CELLS[1::2], strict=True):
        cells = [
            glyphs[(top == "1", bottom == "1")] * CELL_WIDTH
            for top, bottom in zip(top_row, bottom_row, strict=True)
        ]
        lines.append(CELL_GAP.join(cells).rstrip())

    return lines


def info_lines(info: BannerInfo) -> list[str]:
    """The text shown beside the logo (no colour codes)."""

    thinking = info.thinking_level or "model default"

    if info.workbook_count is None:
        workbooks = "Excel status unknown"
    elif info.workbook_count == 0 and info.excel_open is not None:
        workbooks = "Excel open, no workbook" if info.excel_open else "no visible Excel window"
    elif info.workbook_count == 1:
        workbooks = "1 workbook open"
    else:
        workbooks = f"{info.workbook_count} workbooks open"

    return [
        f"Excella v{info.version}",
        "Agentic AI coworker for Microsoft Excel",
        "",
        f"{info.model} · thinking: {thinking} · {workbooks}",
        "Overwrites need your approval · plans are revalidated on live data",
        "/undo · /redo · /exit    Ctrl+Z can't undo Excella's changes",
    ]


def render_banner(
    info: BannerInfo,
    *,
    color: bool = False,
    unicode: bool = True,
    gaps: bool = False,
) -> str:
    logo = logo_lines(unicode=unicode, gaps=gaps)
    text = info_lines(info)

    if not unicode:
        text = [line.replace("·", "|") for line in text]
    logo_width = CELL_WIDTH * 3 + len(CELL_GAP) * 2

    green = "\033[38;2;{};{};{}m".format(*LOGO_GREEN) if color else ""
    reset = RESET if color else ""
    bold = BOLD if color else ""
    dim = DIM if color else ""

    lines = []

    for index, (cells, words) in enumerate(zip(logo, text, strict=True)):
        styled_words = f"{bold}{words}{reset}" if index == 0 else f"{dim}{words}{reset}"
        padded_cells = cells.ljust(logo_width)
        lines.append(f"  {green}{padded_cells}{reset}   {styled_words}".rstrip())

    return "\n" + "\n".join(lines) + "\n"


def _enable_windows_ansi(stream: TextIO) -> bool:
    """Turn on virtual-terminal processing for a Windows console."""

    if sys.platform != "win32":
        return True

    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32  # type: ignore[attr-defined]
        handle = kernel32.GetStdHandle(-11 if stream is sys.stdout else -12)
        mode = ctypes.c_uint32()

        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False

        enable_virtual_terminal_processing = 0x0004
        return bool(kernel32.SetConsoleMode(handle, mode.value | enable_virtual_terminal_processing))

    except Exception:  # noqa: BLE001 - colour is optional
        return False


def supports_color(stream: TextIO) -> bool:
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("FORCE_COLOR"):
        return True
    if not hasattr(stream, "isatty") or not stream.isatty():
        return False
    if os.environ.get("TERM") == "dumb":
        return False
    return _enable_windows_ansi(stream)


def is_modern_terminal() -> bool:
    """True for terminals that draw the finer block and braille glyphs."""

    # A legacy console started from VS Code inherits its environment
    # variables, so those alone are not enough.
    if detect_legacy_windows():
        return False

    return bool(os.environ.get("WT_SESSION")) or os.environ.get("TERM_PROGRAM") == "vscode"


def supports_unicode(stream: TextIO) -> bool:
    encoding = getattr(stream, "encoding", None) or "ascii"
    try:
        "█▀▄▆▃·".encode(encoding)
        return True
    except (UnicodeEncodeError, LookupError):
        return False


def print_banner(info: BannerInfo, stream: TextIO | None = None) -> None:
    out = stream or sys.stdout
    out.write(render_banner(
        info,
        color=supports_color(out),
        unicode=supports_unicode(out),
        gaps=is_modern_terminal(),
    ))
    out.flush()
