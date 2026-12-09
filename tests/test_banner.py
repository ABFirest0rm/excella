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
    [(None, "Excel not detected"), (0, "0 workbooks open"), (1, "1 workbook open"), (3, "3 workbooks open")],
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
