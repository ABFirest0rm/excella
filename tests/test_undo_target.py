"""UndoTarget: offline with fakes, plus live checks on temporary workbooks."""

from types import SimpleNamespace

import pytest

import excella.excel.undo_target as undo_target
from excella.excel.undo_target import UndoTarget
from excella.undo import UndoBlockedError
from fakes import FakeApp, FakeBook, FakeSheet, FakeXlwings


@pytest.fixture
def fake(monkeypatch):
    sheet = FakeSheet("Sales")
    book = FakeBook("B.xlsx", [sheet])
    book.fullname = r"C:\work\B.xlsx"
    sheet.book = book
    app = FakeApp(1, [book])
    monkeypatch.setattr(undo_target, "xw", FakeXlwings([app]))
    return SimpleNamespace(app=app, book=book, sheet=sheet)


def test_capture_and_resolve(fake):
    target = UndoTarget.capture("1:B.xlsx", fake.sheet)

    assert target == UndoTarget("1:B.xlsx", r"C:\work\B.xlsx", "Sales")
    assert target.resolve() is fake.sheet


@pytest.mark.parametrize("change", [
    lambda f: setattr(f.book, "fullname", r"C:\other\B.xlsx"),
    lambda f: f.app.books.clear(),
    lambda f: f.book.sheets.clear(),
], ids=["different-path", "workbook-closed", "sheet-gone"])
def test_resolve_refuses(fake, change):
    target = UndoTarget.capture("1:B.xlsx", fake.sheet)
    change(fake)

    with pytest.raises(UndoBlockedError):
        target.resolve()


@pytest.mark.excel
def test_live_resolve_and_refusals(new_workbook, tmp_path):
    book, workbook_id = new_workbook({"Data": [["a"]]}, save_as="target.xlsx")
    target = UndoTarget.capture(workbook_id, book.sheets["Data"])

    assert target.resolve().name == "Data"

    book.sheets["Data"].name = "Renamed"

    with pytest.raises(UndoBlockedError):
        target.resolve()

    book.sheets["Renamed"].name = "Data"
    book.save(str(tmp_path / "saved_as.xlsx"))

    with pytest.raises(UndoBlockedError):
        target.resolve()
