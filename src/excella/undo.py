"""In-memory, session-only undo and redo history.

An entry's ``undo``/``redo`` callables follow one contract:

- raise ``UndoBlockedError`` if nothing was changed (the entry is kept);
- raise anything else if the workbook may be partly changed (all history is
  dropped, because older entries can no longer be trusted);
- return ``None``, or a sentence the user should read.

A forward write calls ``begin`` before touching Excel and then exactly one of
``record``, ``unchanged`` or ``invalidate``. If none of them happens (Ctrl+C,
a crash in the bookkeeping), the history is dropped the next time it is used,
so an older entry is never mistaken for the latest change.

Limits: ``MAX_ENTRIES`` across both stacks, and ``MAX_SNAPSHOT_BYTES`` of
snapshot data. The second counts each entry's *pickled snapshot size*. It is
not a cap on the process's memory: live Python objects take more.
"""

from collections.abc import Callable
from dataclasses import dataclass

MAX_ENTRIES = 20
MAX_SNAPSHOT_BYTES = 50 * 1024 * 1024


@dataclass
class UndoRecord:
    description: str
    undo: Callable[[], str | None]
    redo: Callable[[], str | None]
    size: int = 0  # pickled size of the snapshots this entry keeps
    # If set, the user must accept this warning before the entry is undone.
    confirm: Callable[[], str] | None = None


class UndoBlockedError(Exception):
    """Undo or redo refused before making any changes."""


class UndoFailedError(Exception):
    """Undo or redo stopped partway; the workbook may be partly changed."""


class UndoHistory:
    def __init__(self):
        self.undo_stack: list[UndoRecord] = []
        self.redo_stack: list[UndoRecord] = []
        self.clear()

    def clear(self) -> None:
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.lost_reason: str | None = None
        self.evicted = False  # some older changes fell off the end
        self._notice: str | None = None
        self._pending: str | None = None

    def begin(self, what: str) -> None:
        """Call before changing the workbook."""

        self.settle()
        self._pending = what

    def unchanged(self) -> None:
        """The write announced by ``begin`` changed nothing."""

        self._pending = None

    def settle(self) -> None:
        if self._pending is not None:
            self.invalidate(
                f"{self._pending} was interrupted, so it can't be undone."
            )

    def record(self, entry: UndoRecord) -> None:
        self._pending = None

        if entry.size > MAX_SNAPSHOT_BYTES:
            self.invalidate("The last change is too large to keep for undo.")
            return

        self.undo_stack.append(entry)
        self.redo_stack.clear()
        self.lost_reason = None

        while len(self.undo_stack) > 1 and (
            len(self.undo_stack) > MAX_ENTRIES
            or sum(e.size for e in self.undo_stack) > MAX_SNAPSHOT_BYTES
        ):
            del self.undo_stack[0]
            self.evicted = True

    def invalidate(self, reason: str) -> None:
        """A change happened that cannot be undone, so nothing older may be
        undone either: the user would think it was the latest change."""

        self.clear()
        self.lost_reason = reason
        self._notice = reason

    def take_notice(self) -> str | None:
        """Why history was just dropped, reported once."""

        self.settle()
        notice, self._notice = self._notice, None
        return notice

    def undo(self) -> str | None:
        return self._move(self.undo_stack, self.redo_stack, "undo")

    def redo(self) -> str | None:
        return self._move(self.redo_stack, self.undo_stack, "redo")

    def _move(self, source: list, destination: list, action: str) -> str | None:
        if self._pending is not None:
            self.settle()
            self._notice = None  # the caller shows lost_reason

        if not source:
            return None

        entry = source[-1]

        try:
            note = getattr(entry, action)()
        except UndoBlockedError:
            raise
        except BaseException:
            self.invalidate(f"An earlier {action} did not finish.")
            self._notice = None  # the caller reports the error itself
            raise

        source.pop()
        destination.append(entry)

        return f"{entry.description}. {note}" if note else entry.description


# The history of this process's CLI session.
history = UndoHistory()
