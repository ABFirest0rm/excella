import logging

import pytest
from langchain_core import rate_limiters

import excella.graph as graph
from excella import cli, ui

def test_default_rpm(monkeypatch):
    monkeypatch.delenv("EXCELLA_MAX_RPM", raising=False)

    assert graph.get_max_rpm() == graph.DEFAULT_MAX_RPM


@pytest.mark.parametrize("value, expected", [
    ("12", 12),
    ("30", 30),
    ("0", 0),
    ("1", 1),
])
def test_valid_rpm(monkeypatch, value, expected):
    monkeypatch.setenv("EXCELLA_MAX_RPM", value)

    assert graph.get_max_rpm() == expected


@pytest.mark.parametrize("value", [
    "-1",
    "abc",
    "2.5",
    "",
])
def test_invalid_rpm(monkeypatch, value):
    monkeypatch.setenv("EXCELLA_MAX_RPM", value)

    with pytest.raises(ValueError, match="EXCELLA_MAX_RPM"):
        graph.get_max_rpm()

def test_limiter_configuration():
    limiter = graph.get_rate_limiter(12)

    assert limiter is not None
    assert limiter.requests_per_second == pytest.approx(0.2)
    assert limiter.max_bucket_size == 1


def test_shared_limiter():
    first = graph.get_rate_limiter(12)
    second = graph.get_rate_limiter(12)

    assert first is not None
    assert first is second


def test_different_rpm_separate_limiters():
    first = graph.get_rate_limiter(12)
    second = graph.get_rate_limiter(30)

    assert first is not second


def test_disabled_limiter():
    assert graph.get_rate_limiter(0) is None


def test_negative_rpm():
    with pytest.raises(ValueError, match="EXCELLA_MAX_RPM"):
        graph.get_rate_limiter(-1)


@pytest.mark.parametrize("rpm", [12, 30])
def test_model_rate_limiter(monkeypatch, rpm):
    monkeypatch.setenv("GOOGLE_API_KEY", "test-key")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    monkeypatch.setenv("EXCELLA_MAX_RPM", str(rpm))

    model = graph.build_llm()

    assert model.rate_limiter is not None
    assert model.rate_limiter is graph.get_rate_limiter(rpm)


def test_models_share_limiter(monkeypatch):
    monkeypatch.setenv("GOOGLE_API_KEY", "test-key")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    monkeypatch.setenv("EXCELLA_MAX_RPM", "12")

    first = graph.build_llm()
    second = graph.build_llm()

    assert first.rate_limiter is not None
    assert first.rate_limiter is second.rate_limiter


def test_model_limiter_disabled(monkeypatch):
    monkeypatch.setenv("GOOGLE_API_KEY", "test-key")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    monkeypatch.setenv("EXCELLA_MAX_RPM", "0")

    model = graph.build_llm()

    assert model.rate_limiter is None


# -- starting the limiter clock at startup ------------------------------------

class Clock:
    """Replaces the limiter's monotonic clock; sleeping advances it."""

    def __init__(self):
        self.now = 1000.0
        self.slept = 0.0

    def monotonic(self):
        return self.now

    def sleep(self, seconds):
        self.now += seconds
        self.slept += seconds


@pytest.fixture
def clock(monkeypatch):
    fake = Clock()
    monkeypatch.setattr(rate_limiters, "time", fake)
    monkeypatch.setenv("EXCELLA_MAX_RPM", "12")  # one request per 5 s
    graph.get_rate_limiter.cache_clear()
    yield fake
    graph.get_rate_limiter.cache_clear()


def wait_for_request(clock):
    """Seconds a blocking acquire (what a model call does) has to wait."""

    before = clock.now
    graph.get_rate_limiter(12).acquire()
    return clock.now - before


def test_start_does_not_block_or_take_a_token(clock):
    graph.start_rate_limiter_clock()
    limiter = graph.get_rate_limiter(12)

    assert clock.slept == 0
    assert limiter.last == clock.now
    assert limiter.available_tokens == 0


def test_start_leaves_an_available_token_alone(clock):
    limiter = graph.get_rate_limiter(12)
    limiter.acquire(blocking=False)
    clock.now += 5
    limiter.available_tokens, limiter.last = 1.0, clock.now

    graph.start_rate_limiter_clock()

    assert limiter.available_tokens == 1
    assert limiter.last == clock.now


def test_start_twice_does_not_restart_the_clock(clock):
    graph.start_rate_limiter_clock()
    clock.now += 3
    graph.start_rate_limiter_clock()

    assert wait_for_request(clock) == pytest.approx(2, abs=0.11)


@pytest.mark.parametrize("typing_seconds, expected_wait", [
    (0, 5),    # immediate submission: no worse than before
    (2, 3),
    (5, 0),
    (60, 0),
])
def test_first_request_waits_only_for_the_rest_of_the_interval(
    clock, typing_seconds, expected_wait
):
    graph.start_rate_limiter_clock()
    clock.now += typing_seconds

    assert wait_for_request(clock) == pytest.approx(expected_wait, abs=0.11)


@pytest.mark.parametrize("idle_seconds", [0, 60])
def test_rate_limit_still_applies_after_start(clock, idle_seconds):
    graph.start_rate_limiter_clock()
    clock.now += idle_seconds  # a long wait must not allow a burst

    wait_for_request(clock)
    waits = [wait_for_request(clock) for _ in range(3)]

    assert waits == [pytest.approx(5, abs=0.11)] * 3


def test_start_with_rate_limiting_disabled(clock, monkeypatch, caplog):
    monkeypatch.setenv("EXCELLA_MAX_RPM", "0")

    with caplog.at_level(logging.DEBUG, logger="excella"):
        graph.start_rate_limiter_clock()

    assert clock.slept == 0
    assert "disabled" in caplog.text


@pytest.mark.parametrize("argv, visible", [([], False), (["--debug"], True)])
def test_cli_starts_clock_before_first_prompt(
    clock, monkeypatch, capsys, argv, visible
):
    started_at_prompt = []

    class Session:
        def __init__(self, *args, **kwargs):
            pass

        def prompt(self, *args, **kwargs):
            started_at_prompt.append(graph.get_rate_limiter(12).last)
            return "/exit"

    def no_model():
        raise AssertionError("startup must not create a model request")

    monkeypatch.setattr(cli, "PromptSession", Session)
    monkeypatch.setattr(cli, "get_graph", lambda: object())
    monkeypatch.setattr(graph, "build_llm", no_model)

    try:
        cli.main(["--no-banner", *argv])
    finally:
        ui.configure_logging(False)

    captured = capsys.readouterr()
    assert started_at_prompt == [clock.now]
    assert clock.slept == 0
    assert ("Rate limiter clock started" in captured.out) is visible
    assert "Rate limiter" not in captured.err

