from dataclasses import dataclass

import xlwings as xw

from excella.undo import UndoBlockedError


@dataclass(frozen=True)
class UndoTarget:
    workbook_id: str
    fullname: str
    sheet_name: str

    @classmethod
    def capture(cls, workbook_id: str, sheet):
        return cls(
            workbook_id=workbook_id,
            fullname=sheet.book.fullname,
            sheet_name=sheet.name,
        )

    def resolve(self):
        try:
            pid, workbook_name = self.workbook_id.split(":", 1)

            app = xw.apps[int(pid)]
            book = app.books[workbook_name]

            if book.fullname != self.fullname:
                raise UndoBlockedError("Workbook name or path changed")

            return book.sheets[self.sheet_name]

        except UndoBlockedError:
            raise

        except Exception as exc:
            raise UndoBlockedError(
                "Cannot access original worksheet"
            ) from exc
