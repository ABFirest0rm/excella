from langchain_core.exceptions import ModelRateLimitError

from excella import cli


def test_cli_handles_rate_limit(monkeypatch, capsys):
    inputs = iter(["Calculate total sales", "/exit"])

    class FakePromptSession:
        def __init__(self, *args, **kwargs):
            pass

        def prompt(self, *args, **kwargs):
            return next(inputs)

    monkeypatch.setattr(
        cli,
        "PromptSession",
        FakePromptSession,
    )

    monkeypatch.setattr(cli, "get_graph", lambda: object())

    def failing_turn(*args, **kwargs):
        raise ModelRateLimitError("Quota exceeded")

    monkeypatch.setattr(cli, "run_turn", failing_turn)

    cli.main(["--no-banner", "--no-timing"])

    output = capsys.readouterr().out

    assert "API rate limit or quota exceeded" in output
    assert "Try again later" in output
    assert "check the workbook before retrying" in output
