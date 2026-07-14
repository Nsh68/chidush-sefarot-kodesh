"""זיהוי פסוק מנוקד לעומת מקור (הפניה)."""
from __future__ import annotations

import re

from backend.text_normalize import normalize_for_match, strip_niqqud

HEBREW_RE = re.compile(r"[\u0590-\u05FF]")
NIQQUD_RE = re.compile(r"[\u0591-\u05C7]")
MIN_VERSE_NIQQUD = 3
EMBEDDED_REF_RE = re.compile(r"[\.\s]*[\(\（]([^)\）]{2,60})[\)\）]\s*$")
BOOK_NAMES = (
    "בראשית", "שמות", "ויקרא", "במדבר", "דברים",
    "תהילים", "משלי", "איוב", "שיר השירים", "רות",
    "אסתר", "דניאל", "עזרא", "נחמיה", "דברי הימים",
    "ישעיה", "ישעיהו", "ירמיה", "ירמיהו", "יחזקאל", "הושע", "יואל", "עמוס",
    "מיכה", "נחום", "חבקוק", "צפניה", "חגי", "זכריה", "מלאכי",
)
SOURCE_REF_RE = re.compile(
    r'(כ["\u05F4\u05F3]?\s*[\u05D0-\u05EA\d]+|'
    r'פרק\s*\d+|פסוק\s*\d+)'
)
CHAPTER_VERSE_ONLY_RE = re.compile(
    r'^[\u05D0-\u05EA]{1,2}\s+[\u05D0-\u05EA\d]{1,2}$'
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
    if CHAPTER_VERSE_ONLY_RE.match(t):
        return True
    if SOURCE_REF_RE.search(t) and len(t) < 40:
        return True
    return False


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
    return score


def split_embedded_ref(vocalized_text: str, source: str) -> tuple[str, str]:
    """מפרק תא שמכיל גם פסוק מנוקד וגם (מקור) בסוף."""
    text = vocalized_text.strip()
    if not text:
        return vocalized_text, source
    match = EMBEDDED_REF_RE.search(text)
    if not match:
        return vocalized_text, source
    ref = match.group(1).strip()
    verse = text[: match.start()].strip()
    while len(verse) >= 2 and verse[0] in '"\'“”‘’' and verse[-1] in '"\'“”‘’':
        verse = verse[1:-1].strip()
    if verse and looks_like_source(ref):
        return verse, ref
    return vocalized_text, source


def hebrew_letter_count(text: str) -> int:
    return len(HEBREW_RE.findall(text))


def has_vocalized_verse(text: str, plain_text: str = "") -> bool:
    t = text.strip()
    if not t or looks_like_source(t):
        return False
    n = niqqud_count(t)
    if n < MIN_VERSE_NIQQUD:
        return False
    letters = hebrew_letter_count(t)
    if letters >= 10 and n < max(5, int(letters * 0.07)):
        return False
    # אם העמודה המנוקדת היא עותק של הטקסט הרגיל בלי ניקוד מספיק — נדחה
    if plain_text.strip():
        same_letters = normalize_for_match(strip_niqqud(t)) == normalize_for_match(
            strip_niqqud(plain_text)
        )
        if same_letters and n < max(6, int(max(letters, 1) * 0.12)):
            return False
    return True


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


def validate_quote_for_replace(plain_text: str, vocalized_text: str, source: str) -> str | None:
    """מחזיר הודעת שגיאה בעברית אם לא ניתן להחליף, אחרת None."""
    vocalized_text, source = split_embedded_ref(vocalized_text, source)
    verse, ref = pick_verse_and_ref(vocalized_text, source)
    if not has_vocalized_verse(verse, plain_text):
        if (
            plain_text.strip()
            and vocalized_text.strip()
            and normalize_for_match(strip_niqqud(vocalized_text))
            == normalize_for_match(strip_niqqud(plain_text))
            and niqqud_count(vocalized_text) < max(6, int(hebrew_letter_count(vocalized_text) * 0.12))
        ):
            return (
                "עמודת «טקסט_מנוקד» זהה ל«טקסט_במסמך» בלי ניקוד. "
                "הדביקי שם את הפסוק המנוקד האמיתי."
            )
        if looks_like_source(plain_text.strip()) and not vocalized_text.strip():
            return (
                "בשורה זו עמודת «טקסט_במסמך» נראית כמו מקור, וחסר «טקסט_מנוקד». "
                "מלאי את הפסוק המנוקד בעמודה הנכונה."
            )
        if looks_like_source(verse) or looks_like_source(vocalized_text.strip()):
            return (
                "נמצא רק מקור (למשל «ישעיהו נא ב») בלי פסוק מנוקד. "
                "מלאי את עמודת «טקסט_מנוקד» בטבלה."
            )
        return "חסר טקסט מנוקד בעמודת «טקסט_מנוקד» — לא ניתן להחליף."
    if not (ref.strip() or looks_like_source(source.strip())):
        return "חסר מקור בעמודת «מקור» — ההחלפה חייבת לכלול הפניה בסוגריים."
    return None
