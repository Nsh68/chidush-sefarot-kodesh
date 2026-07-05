"""בודק קידוד cp1255 ל-CSV."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.quotes_loader import _decode_csv_bytes

# simulate Windows Hebrew CSV
text = "טקסט_במסמך,טקסט_מנוקד,מקור\nאף גם זאת,וְאַף גַּם,ויקרא"
raw = text.encode("cp1255")
decoded = _decode_csv_bytes(raw)
assert "טקסט" in decoded, decoded
assert "?" not in decoded[:50]
print("CP1255 decode OK")
