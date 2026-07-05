import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.quote_fields import pick_verse_and_ref
from backend.replacements import build_replacement_text, format_quoted_verse

REF = "בראשית כא ז"
VERSE = (
    "וַתֹּאמֶר מִי מִלֵּל לְאַבְרָהָם הֵינִיקָה בָנִים שָׂרָה "
    "כִּי יָלַדְתִּי בֵן לִזְקֻנָיו."
)

v, r = pick_verse_and_ref(REF, VERSE, REF)
assert v == VERSE and r == REF

result = build_replacement_text(VERSE, REF, REF)
assert result.startswith('"') or result.startswith("\u201c"), result
assert '". (' in result or "\u201d. (" in result, result
assert result.endswith(f"({REF})"), result
close_idx = result.index('"', 1)
paren_idx = result.index("(")
assert close_idx < paren_idx, result

quoted = format_quoted_verse(VERSE)
assert quoted.startswith('"') and quoted.endswith('"')
assert "." not in quoted

print("VOCAL/SOURCE ORDER TESTS PASSED")
