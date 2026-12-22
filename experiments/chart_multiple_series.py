import xlwings as xw


app = xw.App(visible=True, add_book=False)

try:
    app.display_alerts = False
    book = app.books.add()
    sheet = book.sheets[0]
    sheet.name = "ChartTest"

    sheet.range("A1").value = [
        ["Month", "Units", "Sales", "Region", "Expenses"],
        ["Jan", 10, 5000, "South", 3000],
        ["Feb", 15, 7500, "North", 4500],
        ["Mar", 12, 6000, "East", 3500],
        ["Apr", 20, 10000, "West", 5500],
        ["May", 18, 9000, "South", 5000],
    ]

    anchor = sheet.range("G2")

    chart_object = sheet.api.ChartObjects().Add(
        anchor.left,
        anchor.top,
        450,
        280,
    )

    chart = chart_object.Chart
    chart.ChartType = 4

    for column in ["C", "E"]:
        series = chart.SeriesCollection().NewSeries()

        series.Name = f"=ChartTest!${column}$1"
        series.XValues = sheet.range("A2:A6").api
        series.Values = sheet.range(f"{column}2:{column}6").api

    chart.HasTitle = True
    chart.ChartTitle.Text = "Sales vs Expenses"
    chart.HasLegend = True

    print("Series count:", chart.SeriesCollection().Count)

    for i in range(1, chart.SeriesCollection().Count + 1):
        series = chart.SeriesCollection(i)

        print(f"\nSeries {i}")
        print("Name:", series.Name)
        print("Formula:", series.Formula)
        print("Categories:", series.XValues)
        print("Values:", series.Values)

    input("\nInspect chart. Press Enter to rename header...")

    sheet.range("C1").value = "Revenue"
    app.calculate()

    print("Updated series name:", chart.SeriesCollection(1).Name)

    input("\nInspect legend. Press Enter to exit...")

finally:
    app.quit()
