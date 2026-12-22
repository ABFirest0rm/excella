import xlwings as xw


def rightmost_data_column(sheet):
    found = sheet.cells.api.Find(
        What="*",
        After=sheet.range("A1").api,
        LookIn=-4123,       # xlFormulas
        LookAt=2,           # xlPart
        SearchOrder=2,      # xlByColumns
        SearchDirection=2,  # xlPrevious
        MatchCase=False,
        MatchByte=False,
        SearchFormat=False,
    )

    return int(found.Column) if found is not None else 0


def is_available(sheet, area):
    counta = sheet.book.app.api.WorksheetFunction.CountA

    if counta(area.api) != 0:
        return False

    left = area.left
    top = area.top
    right = left + area.width
    bottom = top + area.height

    shapes = sheet.api.Shapes

    for i in range(1, shapes.Count + 1):
        shape = shapes.Item(i)

        if (
            left < shape.Left + shape.Width
            and right > shape.Left
            and top < shape.Top + shape.Height
            and bottom > shape.Top
        ):
            return False

    return True


def find_placement(sheet):
    column = rightmost_data_column(sheet) + 2

    # Eight columns wide, sixteen rows tall.
    # Leave one row between candidate locations.
    for row in range(2, 1000, 17):
        area = sheet.range(
            (row, column),
            (row + 15, column + 7),
        )

        if is_available(sheet, area):
            return area

    raise RuntimeError("No available chart location")


def add_chart(sheet, area):
    return sheet.api.ChartObjects().Add(
        area.left,
        area.top,
        area.width,
        area.height,
    )


app = xw.App(visible=True, add_book=False)

try:
    app.display_alerts = False
    book = app.books.add()
    sheet = book.sheets[0]

    sheet.range("A1").value = [
        ["Product", "Sales", "Expenses"],
        ["Laptop", 5000, 3000],
        ["Monitor", 7500, 4500],
        ["Keyboard", 6000, 3500],
    ]

    # Inflate UsedRange without adding data.
    sheet.range("Z100").color = (255, 255, 0)

    print("UsedRange:", sheet.used_range.address)
    print("Rightmost data column:", rightmost_data_column(sheet))

    # First chart.
    area = find_placement(sheet)
    print("\nFirst placement:", area.address)

    existing = add_chart(sheet, area)
    existing_name = existing.Name

    # Second chart should be positioned below the first.
    area = find_placement(sheet)
    print("Second placement:", area.address)

    partial = None

    try:
        partial = add_chart(sheet, area)

        print("Created:", partial.Name)
        print("Charts before cleanup:", sheet.api.ChartObjects().Count)

        # Simulate failure during chart construction.
        raise RuntimeError("Simulated creation failure")

    except RuntimeError as exc:
        print("Failure:", exc)

        if partial is not None:
            partial.Delete()

    print("Charts after cleanup:", sheet.api.ChartObjects().Count)
    print("Surviving chart:", sheet.api.ChartObjects(1).Name)

    assert sheet.api.ChartObjects().Count == 1
    assert sheet.api.ChartObjects(1).Name == existing_name

    print("Reusable placement:", find_placement(sheet).address)

    # Test cleanup of a newly created disposable worksheet.
    original_sheet_count = len(book.sheets)

    temporary = book.sheets.add("Temporary Dashboard")
    temporary.delete()

    print("Worksheet cleanup:", len(book.sheets) == original_sheet_count)

    input("\nPress Enter to exit...")

finally:
    app.quit()
