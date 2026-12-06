"""Optional LLM bridge (OpenAI-compatible). Fully optional — every skill must
work without a key. Uses stdlib urllib so no extra deps.

Env:
  OPENAI_API_KEY    (or OFFICE_LLM_KEY)   — enables it
  OPENAI_BASE_URL   default https://api.openai.com/v1
  OFFICE_LLM_MODEL  default gpt-4o-mini
"""
from __future__ import annotations

import json
import os
import socket
import urllib.error
import urllib.request


def available() -> bool:
    return bool(os.environ.get("OPENAI_API_KEY") or os.environ.get("OFFICE_LLM_KEY"))


def info() -> dict:
    return {
        "available": available(),
        "base_url": os.environ.get("OPENAI_BASE_URL", "https://api.openai.com/v1"),
        "model": os.environ.get("OFFICE_LLM_MODEL", "gpt-4o-mini"),
    }


def chat(system: str, user: str, *, temperature: float = 0.7,
         max_tokens: int = 2400, timeout: float = 90.0) -> str | None:
    """Return the assistant text, or None if unavailable/failed (callers fall back)."""
    key = os.environ.get("OPENAI_API_KEY") or os.environ.get("OFFICE_LLM_KEY")
    if not key:
        return None
    base = os.environ.get("OPENAI_BASE_URL", "https://api.openai.com/v1").rstrip("/")
    model = os.environ.get("OFFICE_LLM_MODEL", "gpt-4o-mini")
    payload = {
        "model": model,
        "temperature": temperature,
        "max_tokens": max_tokens,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
    }
    req = urllib.request.Request(
        f"{base}/chat/completions",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return (data["choices"][0]["message"]["content"] or "").strip() or None
    except (urllib.error.URLError, socket.timeout, KeyError, IndexError, ValueError, OSError):
        return None
