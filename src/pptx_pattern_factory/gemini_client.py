from __future__ import annotations

import os

from google import genai


class GeminiConfigError(RuntimeError):
    pass


def resolve_gemini_api_key() -> str | None:
    return os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")


def gemini_status_message() -> str:
    if resolve_gemini_api_key():
        return "Gemini API key detected from environment."
    return "Gemini API key not detected. Set GEMINI_API_KEY or GOOGLE_API_KEY before using live generation."


def get_client() -> genai.Client:
    api_key = resolve_gemini_api_key()
    if not api_key:
        raise GeminiConfigError("Gemini API key is not configured. Set GEMINI_API_KEY or GOOGLE_API_KEY.")
    return genai.Client(api_key=api_key)


def generate_slide_plan_json(prompt_text: str, model: str = "gemini-2.5-flash") -> str:
    client = get_client()
    response = client.models.generate_content(model=model, contents=prompt_text)
    text = response.text
    if not text:
        raise RuntimeError("Gemini returned an empty response.")
    return text
