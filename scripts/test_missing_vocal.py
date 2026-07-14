import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.replacements import ReplacementBuildError, build_replacement_text

try:
    build_replacement_text("", "ישעיהו נא ב", "")
    raise AssertionError("expected ReplacementBuildError for source-only row")
except ReplacementBuildError:
    pass

try:
    build_replacement_text("", "ישעיהו נא ב", "הביטו אל אברהם אביכם")
    raise AssertionError("expected ReplacementBuildError when vocalized missing")
except ReplacementBuildError:
    pass

VERSE = "הַבִּיטוּ אֶל אַבְרָהָם אֲבִיכֶם וְאֶל שָׂרָה תְּחוֹלֶלְכֶם"
REF = "ישעיהו נא ב"
result = build_replacement_text(VERSE, REF, "הביטו אל אברהם")
assert "(" in result and ")" in result, result
assert VERSE[:8] in result or "הַב" in result, result

print("MISSING VOCAL TESTS PASSED")
