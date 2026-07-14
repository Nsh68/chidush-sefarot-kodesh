"""בדיקת החלפה לפי סימון ידני במסמך."""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document

from backend.docx_handler import DocxHandler


def main() -> None:
    tmp = Path(tempfile.mkdtemp()) / "manual.docx"
    doc = Document()
    doc.add_paragraph("הקדמה. הביטו אל אברהם אביכם ואל שרה. סיום.")
    doc.save(tmp)

    handler = DocxHandler(tmp)
    plain = "טקסט שלא קיים במסמך בכלל"
    vocal = "הַבִּיטוּ אֶל אַבְרָהָם אֲבִיכֶם"
    source = "ישעיהו נא ב"

    fail = handler.replace_quote(0, plain, vocal, source)
    assert not fail["success"], fail

    paras = handler.get_paragraphs()
    text = paras[0].text
    start = text.index("הביטו אל אברהם אביכם ואל שרה")
    end = start + len("הביטו אל אברהם אביכם ואל שרה")

    preview = handler.preview_replace(
        plain,
        vocal,
        source,
        paragraph_index=0,
        start=start,
        end=end,
    )
    assert preview["found"], preview
    assert preview.get("is_manual") is True
    assert "(" in preview["after"] and ")" in preview["after"], preview["after"]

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
    assert result.get("is_manual") is True
    updated = handler.get_paragraphs()[0].text
    assert "הביטו אל אברהם" not in updated, updated
    assert "הַב" in updated or "אברהם" in updated, updated
    assert "ישעיהו" in updated, updated

    print("MANUAL SELECTION REPLACE TESTS PASSED")


if __name__ == "__main__":
    main()
