import xlwings as xw


app = xw.App(visible=True, add_book=False)

try:
    app.display_alerts = False
    book = app.books.add()
    sheet = book.sheets[0]
    sheet.name = "Sales Data"

    sheet.range("A1").value = [
        ["Product", "Sales", "Expenses"],
        ["Laptop", 5000, 3000],
        ["Monitor", 7500, 4500],
        ["Keyboard", 6000, 3500],
        ["Mouse", 10000, 5500],
    ]

    chart_configs = [
        ("Column", 51, ["B", "C"], "E2"),
        ("Bar", 57, ["B", "C"], "E20"),
        ("Pie", 5, ["B"], "E38"),
    ]

    for name, chart_type, columns, cell in chart_configs:
        anchor = sheet.range(cell)

        obj = sheet.api.ChartObjects().Add(
            anchor.left,
            anchor.top,
            400,
            230,
        )

        chart = obj.Chart
        chart.ChartType = chart_type

        for column in columns:
            series = chart.SeriesCollection().NewSeries()

            series.Name = f"='Sales Data'!${column}$1"
            series.XValues = sheet.range("A2:A5").api
            series.Values = sheet.range(
                f"{column}2:{column}5"
            ).api

        chart.HasTitle = True
        chart.ChartTitle.Text = f"{name} Chart"
        chart.HasLegend = True

        print(f"\n{name} chart")
        print("Type:", chart.ChartType)
        print("Series count:", chart.SeriesCollection().Count)

        for i in range(1, chart.SeriesCollection().Count + 1):
            print(chart.SeriesCollection(i).Formula)

    print("\nTotal charts:", sheet.api.ChartObjects().Count)

    input("\nInspect all three charts. Press Enter to exit...")

finally:
    app.quit()
