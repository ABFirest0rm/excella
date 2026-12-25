"""/undo and /redo in the CLI: local, honest, and no workbook data for the model."""

import pytest

from excella import cli
from excella.undo import UndoBlockedError, UndoFailedError, UndoRecord, history


def fail(error):
    def action():
        raise error

    return action


def test_undo_returns_a_note_without_the_detail_sentence(capsys):
    history.record(UndoRecord(
        "write to Orders!E5", undo=lambda: "Excel shows secret.", redo=lambda: None
    ))

    note = cli.run_history_command("/undo")

    assert "write to Orders!E5" in note and "secret" not in note
    assert "Excel shows secret." in capsys.readouterr().out


@pytest.mark.parametrize(("error", "noted", "kept"), [
    (UndoBlockedError("cell changed"), False, 1),
    (UndoFailedError("stopped halfway"), True, 0),
    (KeyboardInterrupt(), True, 0),
])
def test_failures_are_reported(capsys, error, noted, kept):
    history.record(UndoRecord("write", undo=fail(error), redo=lambda: None))

    note = cli.run_history_command("/undo")

    assert bool(note) is noted
    assert len(history.undo_stack) == kept
    assert "Undo done" not in capsys.readouterr().out


def test_undo_bypasses_the_model_and_notes_it_on_the_next_turn(monkeypatch):
    typed = iter(["/undo", "/redo", "/undo", "what changed?", "again", "/exit"])
    sent = []

    class Session:
        def __init__(self, **kwargs):
            pass

        def __class_getitem__(cls, item):
            return cls

        def prompt(self, *args):
            return next(typed)

    monkeypatch.setattr(cli, "PromptSession", Session)
    monkeypatch.setattr(cli, "get_graph", lambda: None)
    monkeypatch.setattr(cli, "start_rate_limiter_clock", lambda: None)
    monkeypatch.setattr(
        cli, "run_turn",
        lambda graph, graph_input, *args, **kwargs: sent.append(
            graph_input["messages"][0].content
        ),
    )
    history.record(UndoRecord("write to A.B!E5", lambda: None, lambda: None))

    cli.main(["--no-banner"])

    assert len(sent) == 2  # the slash commands never reached the model
    assert sent[0].count("write to A.B!E5") == 3
    assert sent[0].endswith("what changed?")
    assert sent[1] == "again"

def test_nothing_to_undo_says_why(capsys):
    history.invalidate("A write failed after changing the workbook.")

    assert cli.run_history_command("/undo") is None
    assert "A write failed" in capsys.readouterr().out


@pytest.mark.parametrize("answer", ["n", "", KeyboardInterrupt, "y"])
def test_undo_that_needs_confirmation(monkeypatch, capsys, answer):
    removed = []

    def reply(prompt):
        if answer is KeyboardInterrupt:
            raise KeyboardInterrupt
        return answer

    monkeypatch.setattr("builtins.input", reply)
    history.record(UndoRecord(
        "chart at S!A1", undo=lambda: removed.append(1), redo=lambda: None,
        confirm=lambda: "Removes Chart 1.",
    ))

    cli.run_history_command("/undo")

    assert "Removes Chart 1." in capsys.readouterr().out
    assert bool(removed) is (answer == "y")
    assert len(history.undo_stack) == (answer != "y")


def test_empty_undo_mentions_the_limit(capsys):
    for number in range(21):
        history.record(UndoRecord(f"change {number}", lambda: None, lambda: None))

    for _ in range(20):
        cli.run_history_command("/undo")

    capsys.readouterr()
    cli.run_history_command("/undo")

    assert "last 20 changes" in capsys.readouterr().out
