"""הגדרות OCR מתוך .env עם תאימות לאחור."""

from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent.parent
load_dotenv(ROOT / ".env")

DEFAULT_MODEL = "claude-sonnet-5"

# אומדן עלות משוער (USD ל־1M טוקנים) — Claude Sonnet
USD_PER_M_INPUT = 3.0
USD_PER_M_OUTPUT = 15.0

# אומדן לפני הרצה (טוקנים לקריאה אחת)
EST_INPUT_TOKENS_PER_CALL = 1800
EST_OUTPUT_TOKENS_PER_CALL = 600
CALLS_PER_PARAGRAPH = 2

# אומדן לגישת PDF ישירה (עמוד שלם נשלח כתמונה בכל קריאה)
EST_INPUT_TOKENS_PER_PAGE = 2500
EST_OUTPUT_TOKENS_PER_PAGE = 900
CALLS_PER_PAGE = 2  # חילוץ + אימות

MAX_PAGES_PER_RUN = 12


def ocr_provider() -> str:
    return (os.getenv("OCR_PROVIDER") or "anthropic").strip().lower()


def ocr_api_key() -> str | None:
    key = (os.getenv("OCR_API_KEY") or "").strip()
    if key:
        return key
    key = (os.getenv("ANTHROPIC_API_KEY") or "").strip()
    return key or None


def ocr_model() -> str:
    return (os.getenv("OCR_MODEL") or DEFAULT_MODEL).strip()


def ensure_anthropic_env() -> str:
    """מוודא שיש מפתח ומגדיר ANTHROPIC_API_KEY לספרייה."""
    key = ocr_api_key()
    if not key:
        raise ValueError(
            "מפתח API חסר. הוסיפי ל־.env: OCR_API_KEY=... "
            "(או ANTHROPIC_API_KEY=...)"
        )
    os.environ["ANTHROPIC_API_KEY"] = key
    return key


def default_save_dir() -> Path:
    path = Path.home() / "Documents" / "חידוש ספרות קודש"
    path.mkdir(parents=True, exist_ok=True)
    return path


def ocr_jobs_dir() -> Path:
    path = ROOT / "data" / "ocr_jobs"
    path.mkdir(parents=True, exist_ok=True)
    return path


def estimate_cost_usd(paragraph_count: int) -> float:
    calls = max(0, paragraph_count) * CALLS_PER_PARAGRAPH
    inp = calls * EST_INPUT_TOKENS_PER_CALL
    out = calls * EST_OUTPUT_TOKENS_PER_CALL
    return (inp / 1_000_000) * USD_PER_M_INPUT + (out / 1_000_000) * USD_PER_M_OUTPUT


def estimate_cost_pages(page_count: int) -> float:
    """אומדן עלות לגישת PDF ישירה — לפי מספר עמודים (חילוץ + אימות)."""
    calls = max(0, page_count) * CALLS_PER_PAGE
    inp = calls * EST_INPUT_TOKENS_PER_PAGE
    out = calls * EST_OUTPUT_TOKENS_PER_PAGE
    return (inp / 1_000_000) * USD_PER_M_INPUT + (out / 1_000_000) * USD_PER_M_OUTPUT


def cost_from_tokens(input_tokens: int, output_tokens: int) -> float:
    return (input_tokens / 1_000_000) * USD_PER_M_INPUT + (
        output_tokens / 1_000_000
    ) * USD_PER_M_OUTPUT
