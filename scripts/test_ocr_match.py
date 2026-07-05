import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.docx_handler import DocxHandler
from backend.quotes_loader import load_quotes
from backend.text_normalize import find_best_positions

samples = Path(__file__).resolve().parent.parent / "samples"
quotes = load_quotes(samples / "דוגמה.xlsx")
q = quotes[0]

# OCR-like: extra spaces and a missing letter
ocr_text = q.plain_text.replace("יהוה", "יהו").replace("אלהיהם", "אלהי הם")
positions, _ = find_best_positions(ocr_text, q.plain_text)
assert positions, "Fuzzy OCR match should find quote"

handler = DocxHandler(samples / "דוגמה.docx")
matches = handler.locate_quote(q.plain_text)
assert matches, "Locate should find quote in sample doc"
preview = handler.preview_replace(q.plain_text, q.vocalized_text, q.source)
assert preview["found"] and "(" in preview["after"], "Source should appear in preview"
print("OCR/FUZZY TESTS PASSED")
