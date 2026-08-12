from __future__ import annotations

import re
import shutil
from copy import deepcopy
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import _Cell

from backend.replacements import ReplacementBuildError, build_replacement_text
from backend.text_normalize import (
    expand_replacement_span,
    find_best_positions,
    is_partial_match,
    might_contain_quote,
)


@dataclass
class ParagraphInfo:
    index: int
    text: str
    source: str = "paragraph"
    ref_index: int | None = None
    table_index: int | None = None
    row_index: int | None = None


@dataclass
class MatchLocation:
    paragraph_index: int
    start: int
    end: int
    matched_text: str
    source: str = "paragraph"
    ref_index: int | None = None
    table_index: int | None = None
    row_index: int | None = None


@dataclass
class UndoEntry:
    quote_id: int
    source: str
    ref_index: int | None
    table_index: int | None
    row_index: int | None
    cell_index: int | None
    original_text: str
    # העתק של ילדי הפסקה (חוץ מ-pPr) לפני ההחלפה — לשחזור הערות שוליים בביטול
    paragraph_body: list = field(default_factory=list)

class DocxHandler:
    def __init__(self, docx_path: Path):
        self.docx_path = Path(docx_path)
        self.document = Document(str(self.docx_path))
        self.undo_stack: list[UndoEntry] = []
        self.dirty = False
        self._display_cache: list[ParagraphInfo] | None = None
        self._locate_cache: dict[str, list[MatchLocation]] = {}

    def get_paragraphs(self) -> list[ParagraphInfo]:
        if self._display_cache is not None:
            return self._display_cache

        result: list[ParagraphInfo] = []
        idx = 0

        for i, para in enumerate(self.document.paragraphs):
            if para.text.strip():
                result.append(
                    ParagraphInfo(
                        index=idx,
                        text=para.text,
                        source="paragraph",
                        ref_index=i,
                    )
                )
                idx += 1

        for table_index, table in enumerate(self.document.tables):
            for row_index, row in enumerate(table.rows):
                parts = self._table_row_parts(row)
                if parts:
                    text = " | ".join(st for _, st in parts)
                    result.append(
                        ParagraphInfo(
                            index=idx,
                            text=text,
                            source="table",
                            table_index=table_index,
                            row_index=row_index,
                        )
                    )
                    idx += 1

        self._display_cache = result
        return result

    @staticmethod
    def _table_row_parts(row) -> list[tuple[_Cell, str]]:
        return [(cell, cell.text.strip()) for cell in row.cells if cell.text.strip()]

    def _invalidate_cache(self) -> None:
        self._display_cache = None
        self._locate_cache = {}

    def _search_in_text(self, text: str, plain_text: str) -> list[tuple[int, int]]:
        if not might_contain_quote(text, plain_text):
            return []
        positions, _ = find_best_positions(text, plain_text)
        return positions

    def locate_quote(self, plain_text: str) -> list[MatchLocation]:
        if plain_text in self._locate_cache:
            return self._locate_cache[plain_text]

        matches: list[MatchLocation] = []
        plain_stripped = (plain_text or "").strip()
        for display in self.get_paragraphs():
            text = display.text
            if not text:
                continue
            positions = self._search_in_text(text, plain_text)
            for start, end in positions:
                exp_start, exp_end = expand_replacement_span(
                    text, start, end, plain_text
                )
                exp_start, exp_end = self._adjust_match_span(text, exp_start, exp_end)
                matches.append(
                    MatchLocation(
                        paragraph_index=display.index,
                        start=exp_start,
                        end=exp_end,
                        matched_text=text[exp_start:exp_end],
                        source=display.source,
                        ref_index=display.ref_index,
                        table_index=display.table_index,
                        row_index=display.row_index,
                    )
                )
            # אם מצאנו את הציטוט המלא בפסקה — אין צורך לסרוק את כל המסמך לריחוף
            if matches and plain_stripped and plain_stripped in text:
                break

        self._locate_cache[plain_text] = matches
        return matches

    def _display_info(self, display_index: int) -> ParagraphInfo:
        for display in self.get_paragraphs():
            if display.index == display_index:
                return display
        raise ValueError(f"פסקה {display_index} לא נמצאה")

    def _text_at_match(self, match: MatchLocation) -> str:
        if match.source == "paragraph" and match.ref_index is not None:
            return self.document.paragraphs[match.ref_index].text
        if match.source == "table" and match.table_index is not None and match.row_index is not None:
            return self._display_info(match.paragraph_index).text
        return ""

    def preview_replace(
        self,
        plain_text: str,
        vocalized_text: str,
        source: str,
        match_index: int = 0,
        paragraph_index: int | None = None,
        start: int | None = None,
        end: int | None = None,
    ) -> dict:
        try:
            replacement = build_replacement_text(
                vocalized_text, source, plain_text
            )
        except ReplacementBuildError as exc:
            return {
                "found": False,
                "before": "",
                "after": "",
                "matches": [],
                "error": str(exc),
            }

        manual = self._manual_match(paragraph_index, start, end)
        if manual is not None:
            before = self._text_at_match(manual)
            after = before[: manual.start] + replacement + before[manual.end :]
            return {
                "found": True,
                "before": before,
                "after": after,
                "matched_text": manual.matched_text,
                "replacement_text": replacement,
                "is_partial": False,
                "is_manual": True,
                "paragraph_index": manual.paragraph_index,
                "match_index": 0,
                "total_matches": 1,
                "matches": [
                    {
                        "paragraph_index": manual.paragraph_index,
                        "matched_text": manual.matched_text,
                        "context": before[:200],
                    }
                ],
            }

        matches = self.locate_quote(plain_text)
        if not matches:
            return {
                "found": False,
                "before": "",
                "after": "",
                "matches": [],
                "error": (
                    "לא נמצא במסמך — סמני את הקטע במסמך ולחצי שוב על «החלף»"
                ),
            }

        if match_index >= len(matches):
            match_index = 0

        match = matches[match_index]
        before = self._text_at_match(match)
        adj_start, adj_end = self._adjust_match_span(
            before, match.start, match.end
        )
        after = before[:adj_start] + replacement + before[adj_end:]
        partial = is_partial_match(match.matched_text, plain_text)

        return {
            "found": True,
            "before": before,
            "after": after,
            "matched_text": match.matched_text,
            "replacement_text": replacement,
            "is_partial": partial,
            "is_manual": False,
            "paragraph_index": match.paragraph_index,
            "match_index": match_index,
            "total_matches": len(matches),
            "matches": [
                {
                    "paragraph_index": m.paragraph_index,
                    "matched_text": m.matched_text,
                    "context": self._text_at_match(m)[:200],
                }
                for m in matches
            ],
        }

    def replace_quote(
        self,
        quote_id: int,
        plain_text: str,
        vocalized_text: str,
        source: str,
        match_index: int = 0,
        paragraph_index: int | None = None,
        start: int | None = None,
        end: int | None = None,
        use_niqqud: bool = True,
    ) -> dict:
        try:
            replacement = build_replacement_text(
                vocalized_text, source, plain_text, use_niqqud=use_niqqud,
            )
        except ReplacementBuildError as exc:
            return {"success": False, "error": str(exc)}

        manual = self._manual_match(paragraph_index, start, end)
        if manual is not None:
            match = manual
        else:
            matches = self.locate_quote(plain_text)
            if not matches:
                return {
                    "success": False,
                    "error": (
                        "הציטוט לא נמצא במסמך — סמני את הקטע במסמך "
                        "ולחצי שוב על «החלף»"
                    ),
                }
            if match_index >= len(matches):
                match_index = 0
            match = matches[match_index]

        applied = self._apply_replacement(
            match,
            replacement,
            quote_id,
            plain_text=plain_text,
            adjust_span=True,
        )
        if not applied:
            return {"success": False, "error": "לא ניתן להחליף במיקום שנמצא"}

        self._invalidate_cache()
        self.dirty = True
        updated_para = self._display_info(match.paragraph_index)

        return {
            "success": True,
            "paragraph_index": match.paragraph_index,
            "replacement_text": replacement,
            "paragraph_text": updated_para.text,
            "is_manual": manual is not None,
            "dirty": True,
        }

    def _manual_match(
        self,
        paragraph_index: int | None,
        start: int | None,
        end: int | None,
    ) -> MatchLocation | None:
        if paragraph_index is None or start is None or end is None:
            return None
        if start < 0 or end <= start:
            return None
        try:
            display = self._display_info(paragraph_index)
        except ValueError:
            return None
        text = display.text
        if end > len(text):
            return None
        return MatchLocation(
            paragraph_index=display.index,
            start=start,
            end=end,
            matched_text=text[start:end],
            source=display.source,
            ref_index=display.ref_index,
            table_index=display.table_index,
            row_index=display.row_index,
        )

    def _adjust_match_span(self, text: str, start: int, end: int) -> tuple[int, int]:
        """מרחיב את טווח ההחלפה כדי לכלול גרשיים יתומים או זנב ישן."""
        quote_chars = set('"\'\u05f3\u05f4\u201c\u201d\u2018\u2019')

        while start > 0 and text[start - 1] in quote_chars:
            start -= 1

        while end < len(text) and text[end] in quote_chars:
            end += 1

        tail = re.match(
            r'\s*(?:\.\s*\([^)]{1,60}\))?\s*["\'\u05f4\u201d]?\s*',
            text[end:],
        )
        if tail and tail.group().strip():
            end += tail.end()

        return start, end

    def _apply_replacement(
        self,
        match: MatchLocation,
        replacement: str,
        quote_id: int,
        plain_text: str = "",
        adjust_span: bool = True,
    ) -> bool:
        if match.source == "paragraph" and match.ref_index is not None:
            para = self.document.paragraphs[match.ref_index]
            original_text = para.text
            paragraph_body = self._snapshot_paragraph_body(para)
            start, end = match.start, match.end
            start, end = expand_replacement_span(
                original_text, start, end, plain_text
            )
            if adjust_span:
                start, end = self._adjust_match_span(original_text, start, end)
            new_text = original_text[:start] + replacement + original_text[end:]
            note_refs = self._extract_note_refs(para)
            note_refs = [
                (
                    self._map_note_offset_through_replace(
                        off, start, end, len(replacement)
                    ),
                    el,
                )
                for off, el in note_refs
            ]
            self._set_paragraph_text(para, new_text, note_refs=note_refs)
            self.undo_stack.append(
                UndoEntry(
                    quote_id=quote_id,
                    source="paragraph",
                    ref_index=match.ref_index,
                    table_index=None,
                    row_index=None,
                    cell_index=None,
                    original_text=original_text,
                    paragraph_body=paragraph_body,
                )
            )
            return True

        if (
            match.source == "table"
            and match.table_index is not None
            and match.row_index is not None
        ):
            return self._replace_in_table_row(
                match,
                replacement,
                quote_id,
                plain_text=plain_text,
                adjust_span=adjust_span,
            )

        return False

    def _replace_in_table_row(
        self,
        match: MatchLocation,
        replacement: str,
        quote_id: int,
        plain_text: str = "",
        adjust_span: bool = True,
    ) -> bool:
        assert match.table_index is not None
        assert match.row_index is not None

        row = self.document.tables[match.table_index].rows[match.row_index]
        parts = self._table_row_parts(row)
        if not parts:
            return False

        # הרחבה על טקסט השורה המלא (כמו בתצוגה) ואז מיפוי לתא
        display_text = " | ".join(st for _, st in parts)
        span_start, span_end = expand_replacement_span(
            display_text, match.start, match.end, plain_text
        )
        if adjust_span:
            span_start, span_end = self._adjust_match_span(
                display_text, span_start, span_end
            )

        offset = 0
        for cell_index, (cell, stripped) in enumerate(parts):
            if cell_index > 0:
                offset += 3
            cell_start = offset
            cell_end = offset + len(stripped)
            if cell_start <= span_start < cell_end:
                local_start = span_start - cell_start
                local_end = min(span_end - cell_start, len(stripped))
                cell_text = cell.text
                lead = cell_text.find(stripped)
                if lead < 0:
                    lead = 0
                abs_start = lead + local_start
                abs_end = lead + local_end
                original_text = cell_text
                new_text = cell_text[:abs_start] + replacement + cell_text[abs_end:]
                first_para = cell.paragraphs[0] if cell.paragraphs else None
                paragraph_body = (
                    self._snapshot_paragraph_body(first_para) if first_para else []
                )
                self._set_cell_text(cell, new_text)
                self.undo_stack.append(
                    UndoEntry(
                        quote_id=quote_id,
                        source="table",
                        ref_index=None,
                        table_index=match.table_index,
                        row_index=match.row_index,
                        cell_index=cell_index,
                        original_text=original_text,
                        paragraph_body=paragraph_body,
                    )
                )
                return True
            offset = cell_end
        return False

    def update_paragraph_text(self, display_index: int, new_text: str) -> dict:
        try:
            info = self._display_info(display_index)
        except ValueError as e:
            return {"success": False, "error": str(e)}

        normalized = new_text.replace("\r\n", "\n").replace("\r", "\n")
        if info.text == normalized:
            return {
                "success": True,
                "changed": False,
                "paragraph_index": display_index,
                "text": normalized,
            }

        if info.source == "paragraph" and info.ref_index is not None:
            para = self.document.paragraphs[info.ref_index]
            # שמירת מצב לפני העריכה כדי לאפשר Ctrl+Z על עריכה ידנית
            self.undo_stack.append(
                UndoEntry(
                    quote_id=-1,
                    source="paragraph",
                    ref_index=info.ref_index,
                    table_index=None,
                    row_index=None,
                    cell_index=None,
                    original_text=para.text,
                    paragraph_body=self._snapshot_paragraph_body(para),
                )
            )
            self._set_paragraph_text(para, normalized)
        elif (
            info.source == "table"
            and info.table_index is not None
            and info.row_index is not None
        ):
            self._set_table_row_text(info.table_index, info.row_index, normalized)
        else:
            return {"success": False, "error": "לא ניתן לערוך פסקה זו"}

        self._invalidate_cache()
        self.dirty = True
        updated = self._display_info(display_index)
        return {
            "success": True,
            "changed": True,
            "paragraph_index": display_index,
            "text": updated.text,
        }

    def merge_with_next(
        self,
        display_index: int,
        first_text: str | None = None,
        second_text: str | None = None,
    ) -> dict:
        """מאחד פסקת תצוגה עם הפסקה הבאה (לחיצת Delete בסוף פסקה)."""
        try:
            first = self._display_info(display_index)
            second = self._display_info(display_index + 1)
        except ValueError:
            return {"success": False, "error": "אין פסקה הבאה לאיחוד"}

        if first.source != "paragraph" or second.source != "paragraph":
            return {
                "success": False,
                "error": "איחוד פסקאות נתמך בין פסקאות טקסט רגילות (לא שורות טבלה)",
            }
        if first.ref_index is None or second.ref_index is None:
            return {"success": False, "error": "לא ניתן לאחד פסקאות אלה"}
        if second.ref_index <= first.ref_index:
            return {"success": False, "error": "סדר פסקאות לא תקין"}

        para_a = self.document.paragraphs[first.ref_index]
        para_b = self.document.paragraphs[second.ref_index]

        text_a = (
            first_text
            if first_text is not None
            else para_a.text
        ).replace("\r\n", "\n").replace("\r", "\n")
        text_b = (
            second_text
            if second_text is not None
            else para_b.text
        ).replace("\r\n", "\n").replace("\r", "\n")

        notes_a = self._extract_note_refs(para_a)
        # אם הטקסט מה-DOM שונה — ממפים מחדש
        if text_a != para_a.text and notes_a:
            notes_a = [
                (self._map_char_offset(para_a.text, text_a, off), el)
                for off, el in notes_a
            ]
        notes_b = self._extract_note_refs(para_b)
        if text_b != para_b.text and notes_b:
            notes_b = [
                (self._map_char_offset(para_b.text, text_b, off), el)
                for off, el in notes_b
            ]
        notes_b = [(off + len(text_a), el) for off, el in notes_b]

        combined = text_a + text_b
        self._set_paragraph_text(para_a, combined, note_refs=notes_a + notes_b)

        # מוחקים פסקאות ריקות ביניהן ואת הפסקה השנייה
        for idx in range(second.ref_index, first.ref_index, -1):
            el = self.document.paragraphs[idx]._element
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)

        # שינוי מבני משנה את אינדקסי הפסקאות — מבטלים היסטוריית ביטול קודמת
        self.undo_stack.clear()
        self._invalidate_cache()
        self.dirty = True
        paragraphs = self.get_paragraphs()
        return {
            "success": True,
            "paragraph_index": display_index,
            "caret_offset": len(text_a),
            "paragraphs": [
                {"index": p.index, "text": p.text, "source": p.source}
                for p in paragraphs
            ],
        }

    def split_paragraph(
        self,
        display_index: int,
        offset: int,
        text: str | None = None,
    ) -> dict:
        """מפצל פסקה באופסט נתון (לחיצת Enter)."""
        try:
            info = self._display_info(display_index)
        except ValueError as e:
            return {"success": False, "error": str(e)}

        if info.source != "paragraph" or info.ref_index is None:
            return {
                "success": False,
                "error": "פיצול נתמך בפסקאות טקסט רגילות בלבד",
            }

        para = self.document.paragraphs[info.ref_index]
        current = (
            text if text is not None else para.text
        ).replace("\r\n", "\n").replace("\r", "\n")
        if offset < 0 or offset > len(current):
            return {"success": False, "error": "מיקום פיצול לא תקין"}

        left = current[:offset]
        right = current[offset:]
        notes = self._extract_note_refs(para)
        if current != para.text and notes:
            notes = [
                (self._map_char_offset(para.text, current, off), el)
                for off, el in notes
            ]
        notes_left = [(off, el) for off, el in notes if off <= offset]
        notes_right = [
            (max(0, off - offset), el) for off, el in notes if off > offset
        ]

        self._set_paragraph_text(para, left, note_refs=notes_left)

        # יוצרים פסקה חדשה אחרי הנוכחית
        new_p = OxmlElement("w:p")
        pPr = para._element.find(qn("w:pPr"))
        if pPr is not None:
            new_p.insert(0, deepcopy(pPr))
        para._element.addnext(new_p)

        # ממלאים את הפסקה החדשה דרך python-docx
        self._invalidate_cache()
        # אחרי שינוי XML מחדשים את כתובת הפסקה החדשה
        new_para = None
        for candidate in self.document.paragraphs:
            if candidate._element is new_p:
                new_para = candidate
                break
        if new_para is None:
            return {"success": False, "error": "יצירת פסקה חדשה נכשלה"}

        self._set_paragraph_text(new_para, right, note_refs=notes_right)
        # שינוי מבני משנה את אינדקסי הפסקאות — מבטלים היסטוריית ביטול קודמת
        self.undo_stack.clear()
        self._invalidate_cache()
        self.dirty = True
        paragraphs = self.get_paragraphs()
        return {
            "success": True,
            "paragraph_index": display_index,
            "new_paragraph_index": display_index + 1,
            "caret_offset": 0,
            "paragraphs": [
                {"index": p.index, "text": p.text, "source": p.source}
                for p in paragraphs
            ],
        }

    def _set_table_row_text(
        self, table_index: int, row_index: int, new_text: str
    ) -> None:
        row = self.document.tables[table_index].rows[row_index]
        parts = self._table_row_parts(row)
        if not parts:
            return
        if " | " in new_text:
            segments = new_text.split(" | ")
            for i, (cell, _) in enumerate(parts):
                self._set_cell_text(cell, segments[i] if i < len(segments) else "")
        else:
            self._set_cell_text(parts[0][0], new_text)
            for cell, _ in parts[1:]:
                self._set_cell_text(cell, "")

    def persist_to_disk(self) -> bool:
        """שומר את המצב הנוכחי לקובץ בתיקיית הסשן — בלי לאפס dirty ובלי טעינה מחדש.

        מטרה: עמידות מפני אתחול שרת. אחרי כל החלפה/עריכה הקובץ בדיסק מעודכן,
        כך שאם התהליך נטען מחדש (למשל --reload) העבודה לא הולכת לאיבוד.
        """
        try:
            tmp_path = self.docx_path.with_suffix(".tmp.docx")
            if tmp_path.exists():
                tmp_path.unlink()
            self.document.save(str(tmp_path))
            tmp_path.replace(self.docx_path)
            return True
        except Exception:
            return False

    def save(self) -> dict:
        # תמיד כותבים את המצב הנוכחי לדיסק (הקובץ בתיקיית הסשן),
        # גם אם dirty=False — כדי שההורדה למשתמשת תשקף את כל העבודה.
        backup_path = self.docx_path.with_suffix(".backup.docx")
        if self.docx_path.exists() and not backup_path.exists():
            try:
                shutil.copy2(self.docx_path, backup_path)
            except OSError:
                pass

        was_dirty = self.dirty
        tmp_path = self.docx_path.with_suffix(".tmp.docx")
        if tmp_path.exists():
            tmp_path.unlink()
        self.document.save(str(tmp_path))
        tmp_path.replace(self.docx_path)
        # טוען מחדש מהדיסק כדי שהמשך ההחלפות יעבוד על הקובץ השמור
        self.document = Document(str(self.docx_path))
        self._invalidate_cache()
        self.dirty = False
        return {
            "success": True,
            "saved": True,
            "changed": bool(was_dirty),
            "path": str(self.docx_path),
            "backup_path": str(backup_path) if backup_path.exists() else "",
            "docx_name": self.docx_path.name,
        }

    def _set_paragraph_text(
        self,
        paragraph,
        new_text: str,
        *,
        note_refs: list[tuple[int, object]] | None = None,
    ) -> None:
        """מחליף תוכן פסקה תוך שמירת pPr, RTL, והפניות להערות שוליים/סוף."""
        p = paragraph._element
        pPr = p.find(qn("w:pPr"))
        old_text = paragraph.text

        if note_refs is None:
            note_refs = self._extract_note_refs(paragraph)
            if note_refs and old_text != new_text:
                note_refs = [
                    (self._map_char_offset(old_text, new_text, off), el)
                    for off, el in note_refs
                ]

        # שמירת עיצוב run ראשון (גופן וכו') לפני המחיקה
        saved_rPr = None
        for child in p.iterchildren():
            if child.tag == qn("w:r"):
                rPr = child.find(qn("w:rPr"))
                if rPr is not None:
                    saved_rPr = deepcopy(rPr)
                break
            if child.tag == qn("w:hyperlink"):
                inner = child.find(qn("w:r"))
                if inner is not None:
                    rPr = inner.find(qn("w:rPr"))
                    if rPr is not None:
                        saved_rPr = deepcopy(rPr)
                        break

        for child in list(p):
            if child is pPr:
                continue
            p.remove(child)

        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p.insert(0, pPr)

        if pPr.find(qn("w:bidi")) is None:
            pPr.append(OxmlElement("w:bidi"))

        # מיון הערות לפי מיקום; כמה הערות באותו אופסט נשמרות בסדר המקורי
        placed: list[tuple[int, int, object]] = []
        for order, (off, el) in enumerate(note_refs or []):
            clamped = max(0, min(int(off), len(new_text)))
            placed.append((clamped, order, el))
        placed.sort(key=lambda t: (t[0], t[1]))

        def add_text_run(text_chunk: str) -> None:
            if not text_chunk:
                return
            run = paragraph.add_run(text_chunk)
            r = run._element
            rPr = r.find(qn("w:rPr"))
            if saved_rPr is not None:
                if rPr is not None:
                    r.remove(rPr)
                r.insert(0, deepcopy(saved_rPr))
                rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            if rPr.find(qn("w:rtl")) is None:
                rPr.append(OxmlElement("w:rtl"))

        cursor = 0
        for offset, _, note_el in placed:
            if offset > cursor:
                add_text_run(new_text[cursor:offset])
                cursor = offset
            p.append(deepcopy(note_el))
        if cursor < len(new_text):
            add_text_run(new_text[cursor:])
        elif not new_text and not placed:
            add_text_run("")

    @staticmethod
    def _snapshot_paragraph_body(paragraph) -> list:
        p = paragraph._element
        pPr = p.find(qn("w:pPr"))
        return [deepcopy(child) for child in list(p) if child is not pPr]

    def _restore_paragraph_body(self, paragraph, body_children: list) -> None:
        p = paragraph._element
        pPr = p.find(qn("w:pPr"))
        for child in list(p):
            if child is pPr:
                continue
            p.remove(child)
        for child in body_children:
            p.append(deepcopy(child))

    @staticmethod
    def _run_contains_note_ref(run_el) -> bool:
        for el in run_el.iter():
            tag = el.tag
            if tag in (qn("w:footnoteReference"), qn("w:endnoteReference")):
                return True
        return False

    def _extract_note_refs(self, paragraph) -> list[tuple[int, object]]:
        """מחלץ הפניות להערות עם מיקום תו בטקסט הנראה (para.text)."""
        p = paragraph._element
        notes: list[tuple[int, object]] = []
        char_count = 0

        def walk(parent) -> None:
            nonlocal char_count
            for child in parent:
                tag = child.tag
                if tag == qn("w:r"):
                    if self._run_contains_note_ref(child):
                        notes.append((char_count, deepcopy(child)))
                    else:
                        for t in child.findall(".//" + qn("w:t")):
                            if t.text:
                                char_count += len(t.text)
                            if t.tail:
                                char_count += len(t.tail)
                elif tag == qn("w:hyperlink"):
                    walk(child)
                elif tag in (qn("w:footnoteReference"), qn("w:endnoteReference")):
                    # לא צפוי ישירות תחת פסקה, אבל ליתר ביטחון
                    notes.append((char_count, deepcopy(child)))

        walk(p)
        return notes

    @staticmethod
    def _map_note_offset_through_replace(
        offset: int, start: int, end: int, replacement_len: int
    ) -> int:
        if offset <= start:
            return offset
        if offset >= end:
            return offset - (end - start) + replacement_len
        # הערה בתוך הקטע שהוחלף — מצמידים לסוף הטקסט החדש
        return start + replacement_len

    @staticmethod
    def _map_char_offset(old: str, new: str, offset: int) -> int:
        """מיפוי אופסט תו מטקסט ישן לחדש (לעריכה ידנית)."""
        if offset <= 0:
            return 0
        if not old:
            return min(offset, len(new))
        if old == new:
            return min(offset, len(new))
        if offset >= len(old):
            return len(new)

        mapped = len(new)
        for tag, i1, i2, j1, j2 in SequenceMatcher(
            None, old, new, autojunk=False
        ).get_opcodes():
            if offset < i1:
                mapped = j1
                break
            if offset <= i2:
                if tag == "equal":
                    mapped = j1 + (offset - i1)
                elif tag == "replace":
                    if i2 == i1:
                        mapped = j1
                    elif offset == i2:
                        mapped = j2
                    else:
                        frac = (offset - i1) / (i2 - i1)
                        mapped = j1 + int(frac * (j2 - j1))
                else:  # delete
                    mapped = j1 if offset < i2 else j2
                break
            mapped = j2
        return max(0, min(mapped, len(new)))

    def _set_cell_text(self, cell: _Cell, new_text: str) -> None:
        if cell.paragraphs:
            self._set_paragraph_text(cell.paragraphs[0], new_text)
            for para in cell.paragraphs[1:]:
                self._set_paragraph_text(para, "")
        else:
            cell.add_paragraph(new_text)

    def undo_last(self) -> dict:
        if not self.undo_stack:
            return {"success": False, "error": "אין החלפה לביטול"}

        entry = self.undo_stack.pop()
        if entry.source == "paragraph" and entry.ref_index is not None:
            para = self.document.paragraphs[entry.ref_index]
            if entry.paragraph_body:
                self._restore_paragraph_body(para, entry.paragraph_body)
            else:
                self._set_paragraph_text(para, entry.original_text)
        elif (
            entry.source == "table"
            and entry.table_index is not None
            and entry.row_index is not None
            and entry.cell_index is not None
        ):
            row = self.document.tables[entry.table_index].rows[entry.row_index]
            parts = self._table_row_parts(row)
            if entry.cell_index < len(parts):
                cell = parts[entry.cell_index][0]
                if entry.paragraph_body and cell.paragraphs:
                    self._restore_paragraph_body(
                        cell.paragraphs[0], entry.paragraph_body
                    )
                    for para in cell.paragraphs[1:]:
                        self._set_paragraph_text(para, "")
                else:
                    self._set_cell_text(cell, entry.original_text)

        self._invalidate_cache()
        self.dirty = True

        return {
            "success": True,
            "quote_id": entry.quote_id,
        }
