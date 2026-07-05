import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.docx_handler import DocxHandler
from backend.quotes_loader import load_quotes

samples = Path(__file__).resolve().parent.parent / "samples"
handler = DocxHandler(samples / "דוגמה.docx")
quotes = load_quotes(samples / "דוגמה.xlsx")
q = quotes[0]
matches = handler.locate_quote(q.plain_text)
assert len(matches) > 0, "Should find at least one match"
preview = handler.preview_replace(q.plain_text, q.vocalized_text, q.source)
assert preview["found"], "Preview should find quote"
assert "ויקרא" in preview["after"], "Source should be in replacement"
result = handler.replace_quote(q.id, q.plain_text, q.vocalized_text, q.source)
assert result["success"], "Replace should succeed"
undo = handler.undo_last()
assert undo["success"], "Undo should succeed"
paras = handler.get_paragraphs()
edited = paras[0].text + " — עריכה"
result = handler.update_paragraph_text(paras[0].index, edited)
assert result["success"] and result["changed"], "Manual edit should succeed"
assert handler.get_paragraphs()[0].text == edited
print("ALL TESTS PASSED")
