import pytest

import excella.graph as graph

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