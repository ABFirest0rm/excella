"""Unit tests: Python scalar -> Excel formula literal conversion."""

import pytest

from excella.excel.formulas import format_literal


@pytest.mark.parametrize(
    "value, expected",
    [(1002, "1002"), (-50, "-50"), (12.5, "12.5"), (0, "0")],
)
def test_numeric_literals(value, expected):
    assert format_literal(value) == expected


@pytest.mark.parametrize(
    "value, expected",
    [
        ("Laptop", '"Laptop"'),
        ("", '""'),
        ("B2", '"B2"'),
        ('USB "Pro" Hub', '"USB ""Pro"" Hub"'),
        # Formula-like text must remain text.
        ("=SUM(A1:A10)", '"=SUM(A1:A10)"'),
    ],
)
def test_text_literals(value, expected):
    assert format_literal(value) == expected


def test_boolean_literals():
    assert format_literal(True) == "TRUE"
    assert format_literal(False) == "FALSE"


@pytest.mark.parametrize(
    "value",
    [float("nan"), float("inf"), float("-inf"), None, [], {}],
    ids=repr,
)
def test_invalid_literals_rejected(value):
    with pytest.raises((ValueError, TypeError)):
        format_literal(value)
