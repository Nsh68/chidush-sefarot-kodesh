"""זיהוי פסוק מנוקד לעומת מקור (הפניה)."""
from __future__ import annotations

import re

HEBREW_RE = re.compile(r"[\u0590-\u05FF]")
NIQQUD_RE = re.compile(r"[\u0591-\u05C7]")
BOOK_NAMES = (
    "בראשית", "שמות", "ויקרא", "במדבר", "דברים",
    "תהילים", "משלי", "איוב", "שיר השירים", "רות",
    "אסתר", "דניאל", "עזרא", "נחמיה", "דברי הימים",
    "ישעיה", "ירמיה", "יחזקאל", "הושע", "יואל", "עמוס",
    "מיכה", "נחום", "חבקוק", "צפניה", "חגי", "זכריה", "מלאכי",
)
SOURCE_REF_RE = re.compile(
    r'(כ["\u05F4\u05F3]?\s*[\u05D0-\u05EA\d]+|'
    r'[א-ת]["\u05F4\u05F3]?\s*[\u05D0-\u05EA\d]+|'
    r'פרק\s*\d+|פסוק\s*\d+)'
)


def niqqud_count(text: str) -> int:
    return len(NIQQUD_RE.findall(text))


def looks_like_source(text: str) -> bool:
    t = text.strip()
    if not t or len(t) > 70:
        return False
    if niqqud_count(t) >= 4:
        return False
    if any(book in t for book in BOOK_NAMES):
        return True
    if SOURCE_REF_RE.search(t) and len(t) < 40:
        return True
    return len(t) < 25 and niqqud_count(t) == 0 and bool(HEBREW_RE.search(t))


def looks_like_vocalized(text: str) -> bool:
    t = text.strip()
    if not t:
        return False
    n = niqqud_count(t)
    if n >= 3:
        return True
    return len(t) >= 25 and n >= 1


def _score_ref(text: str) -> float:
    if not text:
        return 0.0
    score = 0.0
    if looks_like_source(text):
        score += 12.0
    if len(text) < 30:
        score += 2.0
    if niqqud_count(text) == 0:
        score += 2.0
    if len(text) > 70:
        score -= 10.0
    if niqqud_count(text) >= 5:
        score -= 8.0
    return score


def _score_verse(text: str) -> float:
    if not text:
        return 0.0
    score = 0.0
    n = niqqud_count(text)
    score += min(n, 30) * 0.6
    if len(text) > 25:
        score += 2.0
    if len(text) > 50:
        score += 4.0
    if looks_like_source(text):
        score -= 12.0
    if n == 0 and len(text) > 40:
        score += 3.0
    return score


def pick_verse_and_ref(*fields: str) -> tuple[str, str]:
    """בוחר פסוק מנוקד ומקור מתוך כל השדות — בלי להסתמך על סדר העמודות."""
    unique: list[str] = []
    seen: set[str] = set()
    for raw in fields:
        text = raw.strip()
        if not text or text in seen:
            continue
        seen.add(text)
        unique.append(text)

    if not unique:
        return "", ""

    if len(unique) == 1:
        text = unique[0]
        if looks_like_source(text):
            return "", text
        return text, ""

    ranked = sorted(
        unique,
        key=lambda t: (_score_verse(t), len(t)),
        reverse=True,
    )
    verse = ranked[0] if _score_verse(ranked[0]) > 0 else ""

    ref_candidates = sorted(
        unique,
        key=lambda t: (_score_ref(t), -len(t)),
        reverse=True,
    )
    ref = ""
    for candidate in ref_candidates:
        if candidate == verse:
            continue
        if _score_ref(candidate) > 0:
            ref = candidate
            break

    if not ref:
        for candidate in ref_candidates:
            if candidate != verse and len(candidate) < len(verse or candidate):
                ref = candidate
                break

    if verse and ref and _score_verse(verse) < _score_ref(verse):
        verse, ref = ref, verse

    if not verse:
        verse = max(
            (t for t in unique if t != ref),
            key=lambda t: (len(t), _score_verse(t)),
            default="",
        )

    return verse, ref
