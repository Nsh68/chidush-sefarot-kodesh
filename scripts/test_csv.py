import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from backend.quotes_loader import load_quotes

samples = Path(__file__).resolve().parent.parent / "samples"

for path in sorted(samples.glob("*.csv")) + sorted(samples.glob("*.xlsx")):
    quotes = load_quotes(path)
    assert len(quotes) >= 1, f"No quotes in {path.name}"
    assert quotes[0].plain_text, f"Empty plain text in {path.name}"
    print(f"OK: {path.suffix} ({len(quotes)} quotes)")

print("CSV/XLSX LOADER TESTS PASSED")
