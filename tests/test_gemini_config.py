import os

from pptx_pattern_factory.gemini_client import gemini_status_message, resolve_gemini_api_key


def test_gemini_status_without_key(monkeypatch):
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    monkeypatch.delenv("GOOGLE_API_KEY", raising=False)
    assert resolve_gemini_api_key() is None
    assert "not detected" in gemini_status_message()


def test_gemini_status_with_key(monkeypatch):
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    assert resolve_gemini_api_key() == "test-key"
    assert "detected" in gemini_status_message()
