import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.quote_fields import (
    looks_like_source,
    has_vocalized_verse,
    validate_quote_for_replace,
    niqqud_count,
)
from backend.replacements import build_replacement_text

plain = "למה אנכי ה אלקיך חלא"
vocal = "לָמָּה אֲנִי ה' אֱלֹקֶיךָ חָ\"לָא"
source = "הושע יא ח"

print("plain looks_like_source:", looks_like_source(plain))
print("vocal niqqud:", niqqud_count(vocal))
print("has_vocalized:", has_vocalized_verse(vocal, plain))
print("validate:", validate_quote_for_replace(plain, vocal, source))
print("build:", build_replacement_text(vocal, source, plain))

vocal2 = plain
print("--- plain copy in vocal ---")
print("has_vocalized:", has_vocalized_verse(vocal2, plain))
print("validate:", validate_quote_for_replace(plain, vocal2, source))
