import xlwings as xw
from pprint import pprint

from excella.excel.evaluation import evaluate_formula


def main():
    app = xw.apps.active
    workbook = app.books["Excella_Test_Workbook.xlsx"]
    sheet = workbook.sheets["Sales_2026"]

    formulas = [
        "=SUM(E2:E13)",
        "=AVERAGE(E2:E13)",
        "=COUNT(E2:E13)",
        "=-2146826281",
        "=1/0",
        "=NA()",
        "=TRUE()",
        '="Hello Excella"',
        '=""',
        "=E2:E4",
    ]

    formulas = [
        "100",
        "100+50",
        "Hello",
        '"Hello"',
        '="Hello"',
        "E2",
        "=E2",
        "E2:E4",
        "=E2:E4",
    ]

    for formula in formulas:
        result = evaluate_formula(sheet, formula, allow_arrays=False)

        pprint(result)
        print("-" * 40)


if __name__ == "__main__":
    main()