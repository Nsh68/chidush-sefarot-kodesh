import sys
from pathlib import Path

import httpx

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
samples = Path(__file__).resolve().parent.parent / "samples"

docx = list(samples.glob("*.docx"))[0]
xlsx = list(samples.glob("*.xlsx"))[0]

with httpx.Client(base_url="http://127.0.0.1:8000", timeout=30) as client:
    r = client.get("/")
    assert r.status_code == 200

    with open(docx, "rb") as d, open(xlsx, "rb") as x:
        r = client.post(
            "/api/load",
            files={"docx": (docx.name, d), "quotes_file": (xlsx.name, x)},
        )
    assert r.status_code == 200, r.text

    quotes = client.get("/api/quotes").json()["quotes"]
    assert len(quotes) >= 1

    qid = quotes[0]["id"]
    loc = client.post("/api/locate", json={"quote_id": qid}).json()
    assert loc["found"], loc

    preview = client.post("/api/preview", json={"quote_id": qid}).json()
    assert preview["found"], preview
    assert "ויקרא" in preview["after"]

    replace = client.post("/api/replace", json={"quote_id": qid}).json()
    assert replace["success"], replace

    undo = client.post("/api/undo").json()
    assert undo["success"], undo

    csv_file = list(samples.glob("*.csv"))[0]
    with open(docx, "rb") as d, open(csv_file, "rb") as c:
        r = client.post(
            "/api/load",
            files={"docx": (docx.name, d), "quotes_file": (csv_file.name, c)},
        )
    assert r.status_code == 200, r.text
    quotes = client.get("/api/quotes").json()["quotes"]
    assert len(quotes) >= 1

print("API TESTS PASSED")
