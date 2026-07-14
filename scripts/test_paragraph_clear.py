"""בדיקה שכתיבת פסקה מוחקת תוכן ישן לגמרי."""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from backend.docx_handler import DocxHandler


def add_hyperlink_run(paragraph, text: str) -> None:
    """מוסיף טקסט בתוך hyperlink — מבנה נפוץ ב-Word ששבר החלפות."""
    hyperlink = OxmlElement("w:hyperlink")
    run = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = text
    run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def main() -> None:
    tmp = Path(tempfile.mkdtemp()) / "hyper.docx"
    doc = Document()
    p = doc.add_paragraph()
    add_hyperlink_run(p, "טקסט ישן להחלפה כאן")
    doc.save(tmp)

    handler = DocxHandler(tmp)
    assert "טקסט ישן" in handler.get_paragraphs()[0].text

    vocal = "טֶקְסְט חָדָשׁ מְנֻקָּד לִבְדִיקָה"
    source = "בראשית א א"
    plain = "לא קיים"
    text = handler.get_paragraphs()[0].text
    start = 0
    end = len(text)

    result = handler.replace_quote(
        1,
        plain,
        vocal,
        source,
        paragraph_index=0,
        start=start,
        end=end,
    )
    assert result["success"], result
    updated = handler.get_paragraphs()[0].text
    assert "טקסט ישן" not in updated, updated
    assert "טֶקְסְט" in updated or "חדש" in updated or "חָדָשׁ" in updated, updated
    print("PARAGRAPH CLEAR TESTS PASSED")


if __name__ == "__main__":
    main()
