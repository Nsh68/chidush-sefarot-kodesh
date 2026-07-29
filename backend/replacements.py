import re

from backend.quote_fields import (
    pick_verse_and_ref,
    has_vocalized_verse,
    looks_like_source,
    split_embedded_ref,
)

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
    """מעטף פסוק בגרשיים."""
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


class ReplacementBuildError(ValueError):
    """לא ניתן לבנות טקסט החלפה תקין."""


NIQQUD_RE = re.compile(r"[\u0591-\u05C7]")


def strip_niqqud(text: str) -> str:
    """מסיר ניקוד וטעמי מקרא מטקסט עברי."""
    return NIQQUD_RE.sub("", text)


def build_replacement_text(
    vocalized_text: str,
    source: str,
    plain_text: str = "",
    *,
    use_niqqud: bool = True,
) -> str:
    vocalized_text, source = split_embedded_ref(vocalized_text, source)
    verse, ref = pick_verse_and_ref(vocalized_text, source)
    if not has_vocalized_verse(verse, plain_text):
        if looks_like_source(plain_text.strip()) and not vocalized_text.strip():
            raise ReplacementBuildError(
                "בשורה זו עמודת «טקסט_במסמך» נראית כמו מקור, וחסר «טקסט_מנוקד». "
                "מלאי את הפסוק המנוקד בעמודה הנכונה."
            )
        if looks_like_source(verse) or (
            vocalized_text.strip() and looks_like_source(vocalized_text.strip())
        ):
            raise ReplacementBuildError(
                "נמצא רק מקור (למשל «ישעיהו נא ב») בלי פסוק מנוקד. "
                "מלאי את עמודת «טקסט_מנוקד» בטבלה."
            )
        raise ReplacementBuildError(
            "חסר טקסט מנוקד בעמודת «טקסט_מנוקד» — לא ניתן להחליף."
        )

    if not ref.strip():
        if looks_like_source(source.strip()) and source.strip() != verse.strip():
            ref = source.strip()
        elif plain_text.strip() and looks_like_source(plain_text.strip()):
            ref = plain_text.strip()

    if not ref.strip():
        raise ReplacementBuildError(
            "חסר מקור בעמודת «מקור» — ההחלפה חייבת לכלול הפניה בסוגריים."
        )

    processed = apply_replacement_rules(verse)
    if not use_niqqud:
        processed = strip_niqqud(processed)
    quoted = format_quoted_verse(processed)
    ref = ref.strip()
    if ref and ref != processed:
        return f"{quoted} ({ref})."
    return quoted
