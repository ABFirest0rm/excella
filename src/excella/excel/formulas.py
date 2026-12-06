import math


def format_literal(value: str | int | float | bool) -> str:
    """Convert a Python scalar into an Excel formula literal."""

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"

    if isinstance(value, str):
        escaped = value.replace('"', '""')
        return f'"{escaped}"'

    if isinstance(value, int):
        return str(value)

    if isinstance(value, float):
        if not math.isfinite(value):
            raise ValueError("Excel requires a finite number.")

        return str(value)

    raise TypeError(
        f"Unsupported literal type: {type(value).__name__}"
    )


def build_xlookup_formula(
    lookup_value: str | int | float | bool,
    lookup_array: str,
    return_array: str,
    *,
    lookup_value_is_reference: bool = False,
    if_not_found: str | int | float | bool | None = None,
    match_mode: int = 0,
    search_mode: int = 1,
) -> str:
    """Construct an XLOOKUP formula from trusted references."""

    if type(match_mode) is not int or match_mode not in (-1, 0, 1, 2):
        raise ValueError("Invalid match mode.")

    if type(search_mode) is not int or search_mode not in (-2, -1, 1, 2):
        raise ValueError("Invalid search mode.")

    if not lookup_array or not return_array:
        raise ValueError("Lookup and return arrays are required.")

    if lookup_value_is_reference:
        if not isinstance(lookup_value, str) or not lookup_value:
            raise ValueError("Invalid lookup value reference.")

        value_arg = lookup_value
    else:
        value_arg = format_literal(lookup_value)

    fallback_arg = (
        format_literal(if_not_found)
        if if_not_found is not None
        else ""
    )

    args = [
        value_arg,
        lookup_array,
        return_array,
        fallback_arg,
        str(match_mode),
        str(search_mode),
    ]

    return f"=XLOOKUP({','.join(args)})"