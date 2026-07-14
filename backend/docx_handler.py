from __future__ import annotations

import re
import shutil
from dataclasses import dataclass
from pathlib import Path

from docx import Document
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
    ) -> dict:
        try:
            replacement = build_replacement_text(
                vocalized_text, source, plain_text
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
            start, end = match.start, match.end
            start, end = expand_replacement_span(
                original_text, start, end, plain_text
            )
            if adjust_span:
                start, end = self._adjust_match_span(original_text, start, end)
            new_text = original_text[:start] + replacement + original_text[end:]
            self._set_paragraph_text(para, new_text)
            self.undo_stack.append(
                UndoEntry(
                    quote_id=quote_id,
                    source="paragraph",
                    ref_index=match.ref_index,
                    table_index=None,
                    row_index=None,
                    cell_index=None,
                    original_text=original_text,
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

    def save(self) -> dict:
        if not self.dirty:
            return {"success": True, "saved": False, "message": "אין שינויים לשמירה"}

        backup_path = self.docx_path.with_suffix(".backup.docx")
        if self.docx_path.exists() and not backup_path.exists():
            shutil.copy2(self.docx_path, backup_path)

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
            "path": str(self.docx_path),
            "backup_path": str(backup_path) if backup_path.exists() else "",
            "docx_name": self.docx_path.name,
        }

    def _set_paragraph_text(self, paragraph, new_text: str) -> None:
        """מחליף תוכן פסקה תוך שמירת pPr והבטחת RTL לעברית."""
        from copy import deepcopy

        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        p = paragraph._element
        pPr = p.find(qn("w:pPr"))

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

        # כיוון פסקה מימין לשמאל
        bidi = pPr.find(qn("w:bidi"))
        if bidi is None:
            pPr.append(OxmlElement("w:bidi"))

        run = paragraph.add_run(new_text)
        r = run._element
        rPr = r.find(qn("w:rPr"))
        if saved_rPr is not None:
            if rPr is not None:
                r.remove(rPr)
            r.insert(0, saved_rPr)
            rPr = saved_rPr
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)

        if rPr.find(qn("w:rtl")) is None:
            rPr.append(OxmlElement("w:rtl"))

        # סימון כיוון מפורש לטקסט מעורב (עברית + גרשיים/סוגריים)
        cs = rPr.find(qn("w:cs"))
        if cs is None:
            # לא חובה; rtl מספיק בדרך כלל
            pass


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
                self._set_cell_text(parts[entry.cell_index][0], entry.original_text)

        self._invalidate_cache()
        self.dirty = True

        return {
            "success": True,
            "quote_id": entry.quote_id,
        }
