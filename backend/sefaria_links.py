"""בניית קישורי Sefaria תקינים מתוך מחרוזת מקור עברית."""

from __future__ import annotations

import json
import re
import urllib.error
import urllib.parse
import urllib.request
from functools import lru_cache

SEFARIA_BASE = "https://www.sefaria.org"
_USER_AGENT = "ChidushSefarotKodesh/1.0 (local source linker)"


def normalize_citation(source: str) -> str:
    """מנרמל ציטוט עברי לצורות ש־Sefaria מזהה היטב."""
    s = (source or "").strip()
    if not s:
        return ""
    s = (
        s.replace("\u05f4", '"')  # ״
        .replace("\u05f3", "'")  # ׳
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("״", '"')
        .replace("׳", "'")
    )
    # עמוד תלמודי: עא / ע א / ע'א → ע"א
    s = re.sub(r"(?<!\w)ע\s*[\"']?\s*א(?!\w)", 'ע"א', s)
    s = re.sub(r"(?<!\w)ע\s*[\"']?\s*ב(?!\w)", 'ע"ב', s)
    # רווחים מרובים
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _http_get_json(url: str, timeout: float = 20.0) -> dict | None:
    req = urllib.request.Request(url, headers={"User-Agent": _USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except (urllib.error.HTTPError, urllib.error.URLError, TimeoutError, json.JSONDecodeError):
        return None


@lru_cache(maxsize=512)
def resolve_sefaria_url_ref(citation: str) -> str | None:
    """מחזיר url_ref בסגנון Numbers.19.2 / Berakhot.5a, או None."""
    cleaned = normalize_citation(citation)
    if not cleaned:
        return None

    # כבר קישור מלא ל־Sefaria
    m = re.search(
        r"https?://(?:www\.)?sefaria\.org/([^?\s#]+)", cleaned, flags=re.I
    )
    if m:
        return urllib.parse.unquote(m.group(1)).rstrip("/")

    # כבר נראה כמו ref באנגלית עם נקודות
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9' \-]+(?:\.\d+[ab]?(?:\.\d+)*)+", cleaned):
        return cleaned.replace(" ", "_")

    api = (
        f"{SEFARIA_BASE}/api/name/"
        f"{urllib.parse.quote(cleaned)}"
        f"?type=ref"
    )
    data = _http_get_json(api)
    if not data or not data.get("is_ref"):
        return None
    url_ref = (data.get("url") or "").strip()
    if not url_ref:
        return None
    # עדיפות ל־section (דף תלמודי) על פני segment מוזר כמו 5a.71
    if data.get("is_section") or data.get("is_segment") or data.get("is_node"):
        return url_ref
    return url_ref


def sefaria_url_from_citation(citation: str) -> str | None:
    """מחזיר URL מלא ל־Sefaria, או None אם לא זוהה."""
    url_ref = resolve_sefaria_url_ref(citation)
    if not url_ref:
        return None
    # ממשק עברי נוח למשתמשת
    return f"{SEFARIA_BASE}/{url_ref}?lang=he"


def prefer_correct_url(source: str, model_url: str = "") -> str:
    """מעדיף קישור שנבנה מהציטוט; נופל לקישור המודל רק אם הוא Sefaria תקין."""
    built = sefaria_url_from_citation(source)
    if built:
        return built

    candidate = (model_url or "").strip()
    if not candidate:
        return ""
    if "sefaria.org/" not in candidate.lower():
        return candidate  # קישור חיצוני אחר — משאירים

    # נסה לחלץ ref מהקישור של המודל ולוודא מול ה־API
    m = re.search(
        r"sefaria\.org/([^?\s#]+)", candidate, flags=re.I
    )
    if not m:
        return ""
    ref = urllib.parse.unquote(m.group(1)).rstrip("/")
    # ולידציה קלה מול name API
    check = _http_get_json(
        f"{SEFARIA_BASE}/api/name/{urllib.parse.quote(ref.replace('.', ' '))}?type=ref"
    )
    if check and check.get("is_ref") and check.get("url"):
        return f"{SEFARIA_BASE}/{check['url']}?lang=he"
    return f"{SEFARIA_BASE}/{ref}?lang=he"
