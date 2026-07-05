import sys
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.docx_handler import DocxHandler
from backend.quotes_loader import load_quotes
from backend.text_normalize import is_partial_match

ROOT = Path(__file__).resolve().parent.parent
samples = ROOT / "samples"
quotes = load_quotes(samples / "דוגמה.xlsx")
q = quotes[0]

# במסמך מופיע רק חלק מהפסוק (אמצע)
fragment = "לא מאסתים ולא געלתים לכלתם להפר בריתי"
assert fragment in q.plain_text, "fragment should be part of full plain text"

partial_doc = samples / "_partial_test.docx"
doc = Document()
doc.add_paragraph(f"במאמר מצוטט רק קטע מהפסוק: {fragment} ואחריו המשך.")
doc.save(str(partial_doc))

handler = DocxHandler(partial_doc)
matches = handler.locate_quote(q.plain_text)
assert matches, "Should locate partial fragment in document"
assert is_partial_match(matches[0].matched_text, q.plain_text), "Should be partial match"
assert matches[0].matched_text != q.plain_text, "Highlight span should be shorter than Excel plain"

preview = handler.preview_replace(q.plain_text, q.vocalized_text, q.source)
assert preview["found"], "Preview should work"
assert preview["is_partial"], "Should flag partial match"
assert q.vocalized_text[:20] in preview["after"] or "וְ" in preview["after"], "Full vocalized in replacement"
assert q.source.split()[0] in preview["after"] or "ויקרא" in preview["after"], "Source in parentheses"

result = handler.replace_quote(q.id, q.plain_text, q.vocalized_text, q.source)
assert result["success"], "Replace partial span with full vocalized text"

para_text = handler.document.paragraphs[0].text
assert fragment not in para_text, "Original fragment should be replaced"
assert "(" in para_text, "Source parentheses should appear"

partial_doc.unlink(missing_ok=True)
print("PARTIAL QUOTE TESTS PASSED")
