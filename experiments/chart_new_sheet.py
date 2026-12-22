import xlwings as xw

from excella.excel.references import format_cell_reference


app = xw.App(visible=True, add_book=False)

try:
    app.display_alerts = False
    book = app.books.add()

    source = book.sheets[0]
    source.name = "Company's Sales"

    source.range("A1").value = [
        ["Month", "Sales", "Expenses"],
        ["Jan", 5000, 3000],
        ["Feb", 7500, 4500],
        ["Mar", 6000, 3500],
        ["Apr", 10000, 5500],
    ]

    destination = book.sheets.add(
        "Sales Dashboard",
        after=source,
    )

    anchor = destination.range("B2")

    obj = destination.api.ChartObjects().Add(
        anchor.left,
        anchor.top,
        450,
        280,
    )

    chart = obj.Chart
    chart.ChartType = 51  # Clustered column

    for column in [2, 3]:
        series = chart.SeriesCollection().NewSeries()

        header_ref = format_cell_reference(
            1,
            column,
            absolute_row=True,
            absolute_column=True,
            sheet_name=source.name,
        )

        series.Name = f"={header_ref}"
        series.XValues = source.range("A2:A5").api
        series.Values = source.range(
            (2, column), (5, column)
        ).api

    chart.HasTitle = True
    chart.ChartTitle.Text = "Sales vs Expenses"
    chart.HasLegend = True

    print("Source sheet:", source.name)
    print("Destination sheet:", destination.name)
    print("Source charts:", source.api.ChartObjects().Count)
    print("Destination charts:", destination.api.ChartObjects().Count)

    for i in range(1, chart.SeriesCollection().Count + 1):
        print(chart.SeriesCollection(i).Formula)

    print("Destination cell count:", app.api.WorksheetFunction.CountA(
        destination.used_range.api
    ))

    input("\nInspect dashboard. Press Enter to change source data...")

    source.range("B4").value = 20000
    app.calculate()

    print("Updated values:", chart.SeriesCollection(1).Values)

    input("\nInspect updated chart. Press Enter to exit...")

finally:
    app.quit()
