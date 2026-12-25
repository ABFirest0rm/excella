import pytest

from excella.undo import (
    MAX_ENTRIES,
    MAX_SNAPSHOT_BYTES,
    UndoBlockedError,
    UndoHistory,
    UndoRecord,
)


def write(history, cell, new_value):
    old_value = cell["value"]

    def undo():
        cell["value"] = old_value

    def redo():
        cell["value"] = new_value

    cell["value"] = new_value

    history.record(
        UndoRecord(
            description="Write cell",
            undo=undo,
            redo=redo,
        )
    )

def test_undo_redo():
    history = UndoHistory()
    cell = {"value": 100}

    write(history, cell, 200)

    history.undo()
    assert cell["value"] == 100

    history.redo()
    assert cell["value"] == 200

def test_multiple_undo_redo():
    history = UndoHistory()
    cell = {"value": 100}

    write(history, cell, 200)
    write(history, cell, 300)

    history.undo()
    assert cell["value"] == 200

    history.undo()
    assert cell["value"] == 100

    history.redo()
    assert cell["value"] == 200

    history.redo()
    assert cell["value"] == 300

def test_new_write_clears_redo():
    history = UndoHistory()
    cell = {"value": 100}

    write(history, cell, 200)
    write(history, cell, 300)

    history.undo()
    write(history, cell, 400)

    assert len(history.undo_stack) == 2
    assert not history.redo_stack
    assert history.redo() is None

def test_blocked_undo_preserves_history():
    history = UndoHistory()

    def blocked():
        raise UndoBlockedError("Cell changed")

    history.record(
        UndoRecord("Write", blocked, lambda: None)
    )

    with pytest.raises(UndoBlockedError):
        history.undo()

    assert len(history.undo_stack) == 1
    assert not history.redo_stack

def test_failed_undo_clears_history():
    history = UndoHistory()

    def failed():
        raise RuntimeError("Unexpected failure")

    history.record(
        UndoRecord("Write", failed, lambda: None)
    )

    with pytest.raises(RuntimeError):
        history.undo()

    assert not history.undo_stack
    assert not history.redo_stack

def undone_entry(redo):
    """A history holding one entry that has been undone, ready to redo."""

    history = UndoHistory()
    history.record(UndoRecord("Write", lambda: None, redo))
    history.undo()
    return history

def test_blocked_redo_preserves_history():
    def blocked():
        raise UndoBlockedError("Cell changed")

    history = undone_entry(blocked)

    with pytest.raises(UndoBlockedError):
        history.redo()

    assert len(history.redo_stack) == 1
    assert not history.undo_stack

@pytest.mark.parametrize("error", [RuntimeError, KeyboardInterrupt])
def test_failed_redo_clears_history(error):
    def failed():
        raise error("Unexpected failure")

    history = undone_entry(failed)

    with pytest.raises(error):
        history.redo()

    assert not history.undo_stack
    assert not history.redo_stack

def test_empty_history():
    history = UndoHistory()

    assert history.undo() is None
    assert history.redo() is None

def entry(number, size=0):
    return UndoRecord(f"change {number}", lambda: None, lambda: None, size)


def test_twenty_entries_across_both_stacks():
    history = UndoHistory()

    for number in range(25):
        history.record(entry(number))

    assert history.evicted
    assert [e.description for e in history.undo_stack][0] == "change 5"

    for _ in range(8):
        history.undo()

    assert len(history.undo_stack) + len(history.redo_stack) == MAX_ENTRIES


def test_snapshot_budget_evicts_the_oldest():
    history = UndoHistory()

    for number in range(3):
        history.record(entry(number, size=MAX_SNAPSHOT_BYTES // 2))

    assert [e.description for e in history.undo_stack] == ["change 1", "change 2"]


def test_an_entry_over_the_budget_drops_everything():
    history = UndoHistory()
    history.record(entry(1))

    history.record(entry(2, size=MAX_SNAPSHOT_BYTES + 1))

    assert not history.undo_stack
    assert "too large" in history.take_notice()


@pytest.mark.parametrize("use", ["undo", "redo", "begin", "take_notice"])
def test_a_write_with_no_outcome_drops_history(use):
    history = UndoHistory()
    history.record(entry(1))
    history.begin("The last write")

    getattr(history, use)(*(["next"] if use == "begin" else []))

    assert not history.undo_stack
    assert "interrupted" in history.lost_reason


def test_an_unchanged_write_keeps_history():
    history = UndoHistory()
    history.record(entry(1))
    history.begin("The last write")
    history.unchanged()

    assert history.undo() == "change 1"
