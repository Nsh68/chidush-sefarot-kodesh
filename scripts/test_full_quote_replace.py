# -*- coding: utf-8 -*-
"""בדיקה שהחלפה מוחקת את כל הציטוט המקורי ולא רק קטע חלקי."""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document

from backend.docx_handler import DocxHandler
from backend.replacements import build_replacement_text
from backend.text_normalize import expand_replacement_span


def main() -> None:
    full = (
        "\u05d4\u05d1\u05d9\u05d8\u05d5 \u05d0\u05dc \u05d0\u05d1\u05e8\u05d4\u05dd "
        "\u05d0\u05d1\u05d9\u05db\u05dd \u05d5\u05d0\u05dc \u05e9\u05e8\u05d4 "
        "\u05ea\u05d7\u05d5\u05dc\u05dc\u05db\u05dd"
    )
    vocal = (
        "\u05d4\u05b7\u05d1\u05b4\u05bc\u05d9\u05d8\u05d5\u05bc "
        "\u05d0\u05b6\u05dc \u05d0\u05b7\u05d1\u05b0\u05e8\u05b8\u05d4\u05b8\u05dd "
        "\u05d0\u05b2\u05d1\u05b4\u05d9\u05db\u05b6\u05dd "
        "\u05d5\u05b0\u05d0\u05b6\u05dc \u05e9\u05b8\u05c2\u05e8\u05b8\u05d4 "
        "\u05ea\u05b0\u05bc\u05d7\u05d5\u05b9\u05dc\u05b6\u05dc\u05b0\u05db\u05b6\u05dd"
    )
    source = "\u05d9\u05e9\u05e2\u05d9\u05d4\u05d5 \u05e0\u05d0 \u05d1"

    start = full.index("\u05d4\u05d1\u05d9\u05d8\u05d5 \u05d0\u05dc \u05d0\u05d1\u05e8\u05d4\u05dd")
    end = start + len("\u05d4\u05d1\u05d9\u05d8\u05d5 \u05d0\u05dc \u05d0\u05d1\u05e8\u05d4\u05dd")
    s, e = expand_replacement_span(full, start, end, full)
    assert s == 0 and e == len(full), (s, e)

    built = build_replacement_text(vocal, source, full)
    assert "(" in built and ")" in built, built

    tmp = Path(tempfile.mkdtemp()) / "partial.docx"
    doc = Document()
    doc.add_paragraph(f"BEFORE. {full}. AFTER.")
    doc.save(tmp)

    handler = DocxHandler(tmp)
    text = handler.get_paragraphs()[0].text
    short_start = text.index("\u05d4\u05d1\u05d9\u05d8\u05d5 \u05d0\u05dc \u05d0\u05d1\u05e8\u05d4\u05dd")
    short_end = short_start + len("\u05d4\u05d1\u05d9\u05d8\u05d5 \u05d0\u05dc \u05d0\u05d1\u05e8\u05d4\u05dd")
    result = handler.replace_quote(
        1,
        full,
        vocal,
        source,
        paragraph_index=0,
        start=short_start,
        end=short_end,
    )
    assert result["success"], result
    updated = handler.get_paragraphs()[0].text
    assert full not in updated, updated
    assert source in updated, updated
    assert "BEFORE" in updated and "AFTER" in updated, updated
    print("FULL QUOTE REPLACE TESTS PASSED")


if __name__ == "__main__":
    main()
