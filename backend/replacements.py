import re

from backend.quote_fields import pick_verse_and_ref

YHWH_RE = re.compile(
    r"י[\u0591-\u05C7]*ה[\u0591-\u05C7]*ו[\u0591-\u05C7]*ה[\u0591-\u05C7]*"
)
ELOHIM_RE = re.compile(
    r"א[\u0591-\u05C7]*ל[\u0591-\u05C7]*ה[\u0591-\u05C7]*י[\u0591-\u05C7]*ם"
)
QUOTE_CHARS = frozenset('"\'\u05f3\u05f4\u201c\u201d\u2018\u2019')
OPEN_QUOTE = "\u201c"
CLOSE_QUOTE = "\u201d"


def apply_replacement_rules(vocalized_text: str) -> str:
    text = YHWH_RE.sub("ה'", vocalized_text)
    text = ELOHIM_RE.sub("אֹ-להים", text)
    return text


def format_quoted_verse(text: str) -> str:
    """מעטף פסוק בגרשיים — סגירה לפני הנקודה והמקור."""
    text = text.strip()
    while len(text) >= 2 and text[0] in QUOTE_CHARS and text[-1] in QUOTE_CHARS:
        text = text[1:-1].strip()
    if text and text[0] in QUOTE_CHARS:
        text = text[1:].lstrip()
    if text and text[-1] in QUOTE_CHARS:
        text = text[:-1].rstrip()
    if text.endswith("."):
        text = text[:-1].rstrip()
    return f"{OPEN_QUOTE}{text}{CLOSE_QUOTE}"


def build_replacement_text(
    vocalized_text: str,
    source: str,
    plain_text: str = "",
) -> str:
    verse, ref = pick_verse_and_ref(vocalized_text, source, plain_text)
    if not verse:
        verse = vocalized_text.strip() or source.strip()
        ref = "" if verse else source.strip()

    processed = apply_replacement_rules(verse)
    quoted = format_quoted_verse(processed)
    ref = ref.strip()
    if ref and ref != processed:
        return f"{quoted}. ({ref})"
    return quoted
