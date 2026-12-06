from excella.excel.formulas import format_literal


# Numeric values
assert format_literal(1002) == "1002"
assert format_literal(-50) == "-50"
assert format_literal(12.5) == "12.5"
assert format_literal(0) == "0"

print("PASS: Numeric literals")


# Text values
assert format_literal("Laptop") == '"Laptop"'
assert format_literal("") == '""'
assert format_literal("B2") == '"B2"'

assert (
    format_literal('USB "Pro" Hub')
    == '"USB ""Pro"" Hub"'
)

# Formula-like text must remain text
assert format_literal("=SUM(A1:A10)") == '"=SUM(A1:A10)"'

print("PASS: Text literals")


# Boolean values
assert format_literal(True) == "TRUE"
assert format_literal(False) == "FALSE"

print("PASS: Boolean literals")


# Invalid values
for value in [
    float("nan"),
    float("inf"),
    float("-inf"),
    None,
    [],
    {},
]:
    try:
        format_literal(value)
    except (ValueError, TypeError):
        pass
    else:
        raise AssertionError(f"Accepted invalid literal: {value}")

print("PASS: Invalid literals")

print("\nAll literal formatting tests passed.")