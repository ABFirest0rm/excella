"""Unit tests: startup banner rendering (no terminal, Excel or API needed)."""

import io

import pytest

from excella.banner import (
    LOGO_CELLS,
    BannerInfo,
    info_lines,
    logo_lines,
    print_banner,
    render_banner,
    supports_color,
)


INFO = BannerInfo(
    version="0.1.0",
    model="gemini-3.5-flash-lite",
    thinking_level=None,
    workbook_count=2,
)


def test_logo_reproduces_the_original_cell_design():
    # 12 rows x 3 columns: bars on rows 1-2, 6-7 and 11-12.
    assert LOGO_CELLS == [
        "111", "111", "100", "100", "100", "111",
        "111", "100", "100", "100", "111", "111",
    ]
    assert logo_lines() == [
        "███ ███ ███",
        "███",
        "███ ▄▄▄ ▄▄▄",
        "███ ▀▀▀ ▀▀▀",
        "███",
        "███ ███ ███",
    ]


def test_ascii_logo_fallback():
    assert logo_lines(unicode=False) == [
        "### ### ###",
        "###",
        "### ### ###",
        "### ### ###",
        "###",
        "### ### ###",
    ]


@pytest.mark.parametrize(
    "count, text",
    [(None, "Excel status unknown"), (0, "0 workbooks open"), (1, "1 workbook open"), (3, "3 workbooks open")],
)
def test_workbook_count_wording(count, text):
    info = BannerInfo("0.1.0", "m", None, count)
    assert text in info_lines(info)[3]


def test_info_shows_real_configuration():
    lines = info_lines(BannerInfo("1.2.3", "gemini-x", "low", 2))

    assert lines[0] == "Excella v1.2.3"
    assert lines[3] == "gemini-x · thinking: low · 2 workbooks open"


def test_no_unimplemented_safety_claims():
    text = " ".join(info_lines(INFO)).lower()

    assert "every write" not in text
    assert "overwrites need your approval" in text


def test_commands_line_lists_commands_and_fits_80_columns():
    last = render_banner(INFO).rstrip("\n").split("\n")[-1]

    assert "/undo · /redo · /exit" in last
    assert last.endswith("Ctrl+Z can't undo Excella's changes")
    assert len(last) <= 80


def test_plain_banner_layout():
    banner = render_banner(INFO)

    assert "\033[" not in banner
    lines = banner.strip("\n").split("\n")
    assert lines[0] == "  ███ ███ ███   Excella v0.1.0"
    assert lines[1] == "  ███           Agentic AI coworker for Microsoft Excel"
    assert lines[2] == "  ███ ▄▄▄ ▄▄▄"
    assert lines[3].startswith("  ███ ▀▀▀ ▀▀▀   gemini-3.5-flash-lite · thinking: model default")


def test_color_banner_uses_logo_green_and_resets():
    banner = render_banner(INFO, color=True)

    assert "\033[38;2;78;167;46m" in banner
    assert banner.count("\033[0m") >= 6


def test_ascii_banner_has_no_unicode():
    render_banner(INFO, unicode=False).encode("ascii")


def test_color_disabled_by_no_color(monkeypatch):
    monkeypatch.setenv("NO_COLOR", "1")
    monkeypatch.delenv("FORCE_COLOR", raising=False)
    assert supports_color(io.StringIO()) is False


def test_color_off_when_not_a_terminal(monkeypatch):
    monkeypatch.delenv("NO_COLOR", raising=False)
    monkeypatch.delenv("FORCE_COLOR", raising=False)
    assert supports_color(io.StringIO()) is False


def test_print_banner_falls_back_for_non_unicode_streams(monkeypatch):
    monkeypatch.delenv("FORCE_COLOR", raising=False)
    raw = io.BytesIO()
    stream = io.TextIOWrapper(raw, encoding="ascii")

    print_banner(INFO, stream)
    stream.flush()

    output = raw.getvalue().decode("ascii")
    assert "### ### ###" in output
    assert "gemini-3.5-flash-lite | thinking: model default" in output


@pytest.mark.parametrize("excel_open, text", [
    (True, "Excel open, no workbook"),
    (False, "no visible Excel window"),
    (None, "0 workbooks open"),
])
def test_wording_without_workbooks(excel_open, text):
    info = BannerInfo("0.1.0", "m", None, 0, excel_open)

    assert info_lines(info)[3].endswith(text)


@pytest.mark.parametrize("books, window, expected", [
    (0, True, (0, True)),
    (0, False, (0, False)),
    (2, False, (2, None)),  # the window is only checked when there are none
])
def test_banner_info_distinguishes_closed_from_empty(monkeypatch, books, window, expected):
    from types import SimpleNamespace

    from excella import cli
    from excella.excel import environment

    monkeypatch.setattr(environment, "get_excel_environment",
                        lambda: SimpleNamespace(workbooks=[object()] * books))
    monkeypatch.setattr(environment, "has_visible_excel_window", lambda: window)

    info = cli.banner_info()

    assert (info.workbook_count, info.excel_open) == expected


def test_banner_info_when_excel_cannot_be_queried(monkeypatch):
    from excella import cli
    from excella.excel import environment

    def broken():
        raise OSError("no COM")

    monkeypatch.setattr(environment, "get_excel_environment", broken)

    assert cli.banner_info().workbook_count is None


@pytest.mark.parametrize("windows, expected", [
    ([], False),
    ([("XLMAIN", True)], True),
    ([("XLMAIN", False)], False),  # hidden automation instance
    ([("Notepad", True)], False),
])
def test_visible_excel_window(monkeypatch, windows, expected):
    import win32gui

    from excella.excel.environment import has_visible_excel_window

    monkeypatch.setattr(win32gui, "EnumWindows",
                        lambda visit, extra: [visit(i, extra) for i in range(len(windows))])
    monkeypatch.setattr(win32gui, "GetClassName", lambda i: windows[i][0])
    monkeypatch.setattr(win32gui, "IsWindowVisible", lambda i: windows[i][1])

    assert has_visible_excel_window() is expected


@pytest.mark.parametrize("info", [
    BannerInfo("0.1.0", "m", None, 0, False),
    BannerInfo("0.1.0", "m", None, None),
])
def test_banner_never_claims_excel_is_not_running(info):
    assert "not running" not in info_lines(info)[3]
