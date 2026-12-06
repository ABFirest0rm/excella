import xlwings as xw


app = xw.apps.active
book = app.books["Excella_Lookup_Sales.xlsx"]
sheet = book.sheets["Product Catalogue"]

formulas = [
    '=XLOOKUP("P101",A2:A8,C2:C8)',
    '=XLOOKUP("P102",A2:A8,B2:B8)',
    '=XLOOKUP("P999",A2:A8,B2:B8)',
    '=XLOOKUP("P102",A2:A8,B2:B8,,0,-1)',
    '=XLOOKUP("P101",A2:A8,B2:D8)',
]

for formula in formulas:
    print(f"\nFormula: {formula}")

    result = sheet.api.Evaluate(formula)

    print("Result type:", type(result).__name__)

    try:
        print("Address:", result.Address)
        print("Rows:", result.Rows.Count)
        print("Columns:", result.Columns.Count)

        value = result.Value2

        print("Value:", repr(value))
        print("Value type:", type(value).__name__)

    except AttributeError:
        print("Direct result:", repr(result))

    print("-" * 50)
    