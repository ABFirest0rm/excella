import xlwings as xw


def inspect_area(sheet, address):
    area = sheet.range(address)

    occupied_cells = int(
        sheet.book.app.api.WorksheetFunction.CountA(area.api)
    )

    left = area.left
    top = area.top
    right = left + area.width
    bottom = top + area.height

    overlapping_shapes = []

    shapes = sheet.api.Shapes

    for i in range(1, shapes.Count + 1):
        shape = shapes.Item(i)

        overlaps = (
            left < shape.Left + shape.Width
            and right > shape.Left
            and top < shape.Top + shape.Height
            and bottom > shape.Top
        )

        if overlaps:
            overlapping_shapes.append(shape.Name)

    return {
        "address": address,
        "occupied_cells": occupied_cells,
        "overlapping_shapes": overlapping_shapes,
        "available": (
            occupied_cells == 0
            and not overlapping_shapes
        ),
    }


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
        ["Mouse", 10000, 5500],
    ]

    print("Before chart creation:")
    print(inspect_area(sheet, "E2:L17"))

    # Create an existing chart
    area = sheet.range("E2:L17")

    obj = sheet.api.ChartObjects().Add(
        area.left,
        area.top,
        area.width,
        area.height,
    )

    print("\nCreated:", obj.Name)
    print("Top-left cell:", obj.TopLeftCell.Address)
    print("Bottom-right cell:", obj.BottomRightCell.Address)

    print("\nPlacement checks:")

    # Occupied by source data
    print(inspect_area(sheet, "A1:C5"))

    # Same position as existing chart
    print(inspect_area(sheet, "E2:L17"))

    # Partial overlap
    print(inspect_area(sheet, "F2:M17"))

    # Empty area below existing chart
    print(inspect_area(sheet, "E20:L35"))

    # Simulate a cell becoming occupied during approval
    sheet.range("H22").formula = '=""'

    print("\nAfter adding a visually blank formula:")
    print(inspect_area(sheet, "E20:L35"))

    input("\nPress Enter to exit...")

finally:
    app.quit()
