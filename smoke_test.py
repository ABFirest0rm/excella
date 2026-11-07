import xlwings as xw


def main():
    apps = list(xw.apps)

    print(f"\nExcel instances found: {len(apps)}")
    print("=" * 70)

    for app_index, app in enumerate(apps, start=1):
        print(f"\nINSTANCE {app_index}")
        print(f"PID: {app.pid}")
        print(f"Workbooks: {len(app.books)}")

        for book_index, book in enumerate(app.books, start=1):
            print(f"\n  [{book_index}] {book.name}")
            print(f"      Path: {book.fullname}")

            for sheet in book.sheets:
                visibility = "VISIBLE" if sheet.visible else "HIDDEN"

                print(f"      Sheet: {sheet.name!r} | {visibility}")

                try:
                    used = sheet.used_range

                    print(
                        f"          Used range: {used.address} "
                        f"({used.rows.count} rows x {used.columns.count} cols)"
                    )

                    rows = min(5, used.rows.count)
                    cols = min(8, used.columns.count)

                    preview = used[:rows, :cols].value

                    print("          Preview:")
                    print(f"          {preview}")

                except Exception as e:
                    print(f"          Inspection failed: {e}")

    print("\n" + "=" * 70)
    print("Smoke test complete.")


if __name__ == "__main__":
    main()