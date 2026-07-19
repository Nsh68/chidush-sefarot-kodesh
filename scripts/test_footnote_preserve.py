"""בדיקה: הערות שוליים נשמרות אחרי עריכה / החלפה / ביטול."""
from __future__ import annotations

import tempfile
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from backend.docx_handler import DocxHandler, MatchLocation


def _add_footnote_ref(paragraph, note_id: str = "1") -> None:
    run = OxmlElement("w:r")
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), note_id)
    run.append(ref)
    paragraph._element.append(run)


def _count_footnote_refs(paragraph) -> int:
    return len(paragraph._element.findall(".//" + qn("w:footnoteReference")))


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "notes.docx"
        doc = Document()
        p = doc.add_paragraph("ABCDEFGHIJ")
        _add_footnote_ref(p, "7")
        doc.save(path)

        handler = DocxHandler(path)
        para = handler.document.paragraphs[0]
        assert _count_footnote_refs(para) == 1

        # עריכה ידנית — ההפניה חייבת להישאר
        result = handler.update_paragraph_text(0, "ABCD XXXX EFGHIJ")
        assert result["success"] and result["changed"]
        para = handler.document.paragraphs[0]
        assert _count_footnote_refs(para) == 1, "footnote lost after edit"
        assert "XXXX" in para.text

        # החלפה ידנית בטווח + undo (בלי תלות ב-locate)
        text = para.text
        start = text.index("XXXX")
        end = start + 4
        match = MatchLocation(
            paragraph_index=0,
            start=start,
            end=end,
            matched_text="XXXX",
            source="paragraph",
            ref_index=0,
        )
        applied = handler._apply_replacement(
            match,
            '"YYYY". (מקור)',
            quote_id=1,
            plain_text="XXXX",
            adjust_span=False,
        )
        assert applied
        para = handler.document.paragraphs[0]
        assert _count_footnote_refs(para) == 1, "footnote lost after replace"
        assert "YYYY" in para.text

        undo = handler.undo_last()
        assert undo.get("success"), undo
        para = handler.document.paragraphs[0]
        assert _count_footnote_refs(para) == 1, "footnote lost after undo"
        ref = para._element.find(".//" + qn("w:footnoteReference"))
        assert ref is not None and ref.get(qn("w:id")) == "7"
        assert "XXXX" in para.text

        handler.dirty = True
        saved = handler.save()
        assert saved.get("saved")
        reloaded = Document(str(path))
        assert (
            len(
                reloaded.paragraphs[0]._element.findall(
                    ".//" + qn("w:footnoteReference")
                )
            )
            == 1
        ), "footnote lost after save"

    print("OK — footnote refs preserved through edit/replace/undo/save")


if __name__ == "__main__":
    main()
