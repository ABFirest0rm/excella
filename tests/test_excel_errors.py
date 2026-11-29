from excella.excel.errors import (
    decode_excel_error,
    EXCEL_ERROR_LABELS,
)


results = [
    -2146826281,
    -2146826252,
    -2146826273,
    -2146826259,
    -2146826265,
    -2146826246,
    -2146826288,
    -2146826243,
    -2146826281.0,
    138000.0,
    True,
    "Hello",
]


for result in results:
    error = decode_excel_error(result)

    if error is not None:
        print(
            f"{result!r} -> "
            f"{error.name} ({error.value}) "
            f"{EXCEL_ERROR_LABELS[error]}"
        )
    else:
        print(f"{result!r} -> Not a recognised Excel error")


from excella.excel.errors import is_excel_error


print("\nTesting error detection:")

unknown_error = 0x800AFFFF - (2**32)

results = [
    -2146826281,
    -2146826281.0,
    138000.0,
    unknown_error,
    True,
    100,
]

for result in results:
    print(
        f"{result!r} -> "
        f"is_error={is_excel_error(result)}, "
        f"decoded={decode_excel_error(result)!r}"
    )