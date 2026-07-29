"""הקראה קולית בעברית דרך OpenAI TTS."""

from __future__ import annotations

import os
import re

from dotenv import load_dotenv

from backend.ocr_settings import ROOT

load_dotenv(ROOT / ".env")

_NIQQUD_RE = re.compile(r"[\u0591-\u05C7]")
MAX_TTS_CHARS = 4000
DEFAULT_MODEL = "tts-1"
DEFAULT_VOICE = "nova"


def openai_api_key() -> str | None:
    key = (os.getenv("OPENAI_API_KEY") or "").strip()
    return key or None


def tts_configured() -> bool:
    return bool(openai_api_key())


def tts_model() -> str:
    return (os.getenv("TTS_MODEL") or DEFAULT_MODEL).strip() or DEFAULT_MODEL


def tts_voice() -> str:
    return (os.getenv("TTS_VOICE") or DEFAULT_VOICE).strip() or DEFAULT_VOICE


def strip_niqqud(text: str) -> str:
    return _NIQQUD_RE.sub("", text or "")


def prepare_tts_text(text: str) -> str:
    cleaned = strip_niqqud(text).replace("\r\n", "\n").replace("\r", "\n")
    cleaned = re.sub(r"[ \t]+\n", "\n", cleaned)
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    cleaned = re.sub(r"[ \t]{2,}", " ", cleaned).strip()
    if len(cleaned) > MAX_TTS_CHARS:
        cleaned = cleaned[:MAX_TTS_CHARS].rstrip()
    return cleaned


def synthesize_mp3(text: str) -> bytes:
    """מחזיר MP3 של הטקסט. זורק ValueError על קלט/הגדרות שגויים."""
    key = openai_api_key()
    if not key:
        raise ValueError(
            "חסר OPENAI_API_KEY ב־.env — צרי מפתח ב־platform.openai.com"
        )
    cleaned = prepare_tts_text(text)
    if not cleaned:
        raise ValueError("אין טקסט להקראה")

    try:
        from openai import OpenAI
    except ImportError as e:
        raise ValueError(
            "ספריית openai לא מותקנת. הריצי: pip install openai"
        ) from e

    client = OpenAI(api_key=key)
    response = client.audio.speech.create(
        model=tts_model(),
        voice=tts_voice(),
        input=cleaned,
        response_format="mp3",
    )
    if hasattr(response, "content") and response.content:
        return response.content
    if hasattr(response, "read"):
        return response.read()
    raise ValueError("תשובת TTS ריקה מהשרת")
