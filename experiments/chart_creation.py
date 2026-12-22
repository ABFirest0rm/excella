import xlwings as xw


app = xw.App(visible=True, add_book=False)

try:
    app.display_alerts = False
    book = app.books.add()
    sheet = book.sheets[0]
    sheet.name = "ChartTest"

    # Sample data
    sheet.range("A1").value = [
        ["Month", "Units", "Sales"],
        ["Jan", 10, 5000],
        ["Feb", 15, 7500],
        ["Mar", 12, 6000],
        ["Apr", 20, 10000],
        ["May", 18, 9000],
    ]

    # Create an embedded chart
    anchor = sheet.range("E2")

    chart_object = sheet.api.ChartObjects().Add(
        anchor.left,
        anchor.top,
        450,
        280,
    )

    chart = chart_object.Chart
    chart.ChartType = 4  # xlLine

    # Explicitly construct the data series
    series = chart.SeriesCollection().NewSeries()

    series.Name = "Sales"
    series.XValues = sheet.range("A2:A6").api
    series.Values = sheet.range("C2:C6").api

    chart.HasTitle = True
    chart.ChartTitle.Text = "Monthly Sales"
    chart.HasLegend = False

    # Inspect the created chart
    print("Chart name:", chart_object.Name)
    print("Chart count:", sheet.api.ChartObjects().Count)
    print("Chart type:", chart.ChartType)
    print("Series count:", chart.SeriesCollection().Count)
    print("Series formula:", series.Formula)
    print("Categories:", series.XValues)
    print("Values:", series.Values)

    input("\nInspect chart in Excel. Press Enter to test updates...")

    # Verify live data binding
    sheet.range("C4").value = 15000
    app.calculate()

    print("Updated values:", series.Values)

    input("\nInspect updated chart. Press Enter to exit...")

finally:
    app.quit()
