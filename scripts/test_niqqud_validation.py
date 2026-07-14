import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.quote_fields import (
    has_vocalized_verse,
    split_embedded_ref,
    validate_quote_for_replace,
)
from backend.replacements import ReplacementBuildError, build_replacement_text

PLAIN = "הביטו אל אברהם אביכם"
REF = "ישעיהו נא ב"
VOCAL = "הַבִּיטוּ אֶל אַבְרָהָם אֲבִיכֶם וְאֶל שָׂרָה תְּחוֹלֶלְכֶם"

assert not has_vocalized_verse(PLAIN, PLAIN)
assert has_vocalized_verse(VOCAL, PLAIN)

err = validate_quote_for_replace(PLAIN, PLAIN, REF)
assert err and "זהה" in err, err

verse, ref = split_embedded_ref(f"{VOCAL} ({REF})", "")
assert ref == REF
assert has_vocalized_verse(verse, PLAIN)

try:
    build_replacement_text(PLAIN, REF, PLAIN)
    raise AssertionError("expected ReplacementBuildError for plain duplicate")
except ReplacementBuildError:
    pass

result = build_replacement_text(VOCAL, REF, PLAIN)
assert "(" in result and REF in result, result

print("NIQQUD VALIDATION TESTS PASSED")
