import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.docx_handler import DocxHandler
from backend.replacements import CLOSE_QUOTE, OPEN_QUOTE, build_replacement_text

REF = "בראשית כא ז"
VERSE = (
    "וַתֹּאמֶר מִי מִלֵּל לְאַבְרָהָם הֵינִיקָה בָנִים שָׂרָה "
    "כִּי יָלַדְתִּי בֵן לִזְקֻנָיו."
)

result = build_replacement_text(VERSE, REF, REF)
assert result.startswith(OPEN_QUOTE), repr(result[:5])
assert f"{CLOSE_QUOTE}. (" in result, result
assert result.endswith(f"({REF})"), result
close_idx = result.index(CLOSE_QUOTE)
paren_idx = result.index("(")
assert close_idx < paren_idx, result

handler = DocxHandler.__new__(DocxHandler)
# פורמט שגוי קודם: "פסוק. (מקור)"
old_wrong = f'{OPEN_QUOTE}{VERSE}. ({REF})"'
# ההתאמה מוצאת רק את המקור או חלק מהפסוק
match_start = old_wrong.index(VERSE[:20])
match_end = match_start + len(VERSE)
s, e = handler._adjust_match_span(old_wrong, match_start, match_end)
fixed = old_wrong[:s] + result + old_wrong[e:]
assert fixed.endswith(f"({REF})"), fixed
assert not fixed.endswith('"'), fixed
assert fixed.count(CLOSE_QUOTE) >= 1
idx_close = fixed.index(CLOSE_QUOTE)
idx_paren = fixed.rindex("(")
assert idx_close < idx_paren, fixed

print("QUOTE FORMAT TESTS PASSED")
