"""בדיקה שפסקה אחרי החלפה נשארת עם סימון RTL/bidi."""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document
from docx.oxml.ns import qn

from backend.docx_handler import DocxHandler


def main() -> None:
    tmp = Path(tempfile.mkdtemp()) / "rtl.docx"
    doc = Document()
    p = doc.add_paragraph("הביטו אל אברהם אביכם במסמך")
    # סימון RTL מקורי
    pPr = p._element.get_or_add_pPr()
    from docx.oxml import OxmlElement

    pPr.append(OxmlElement("w:bidi"))
    doc.save(tmp)

    handler = DocxHandler(tmp)
    vocal = "הַבִּיטוּ אֶל אַבְרָהָם אֲבִיכֶם"
    source = "ישעיהו נא ב"
    text = handler.get_paragraphs()[0].text
    start = text.index("הביטו אל אברהם אביכם")
    end = start + len("הביטו אל אברהם אביכם")

    result = handler.replace_quote(
        1,
        "לא קיים",
        vocal,
        source,
        paragraph_index=0,
        start=start,
        end=end,
    )
    assert result["success"], result

    para = handler.document.paragraphs[0]
    pPr = para._element.find(qn("w:pPr"))
    assert pPr is not None and pPr.find(qn("w:bidi")) is not None, "missing bidi"

    run = para.runs[0]
    rPr = run._element.find(qn("w:rPr"))
    assert rPr is not None and rPr.find(qn("w:rtl")) is not None, "missing rtl"

    updated = para.text
    assert "הַב" in updated or "אברהם" in updated, updated
    assert "ישעיהו" in updated, updated
    print("RTL PRESERVE TESTS PASSED")


if __name__ == "__main__":
    main()
