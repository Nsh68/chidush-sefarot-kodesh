from __future__ import annotations

import re
import shutil
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.table import _Cell

from backend.replacements import build_replacement_text
from backend.text_normalize import find_best_positions, is_partial_match, might_contain_quote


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
        for display in self.get_paragraphs():
            text = display.text
            if not text:
                continue
            for start, end in self._search_in_text(text, plain_text):
                matches.append(
                    MatchLocation(
                        paragraph_index=display.index,
                        start=start,
                        end=end,
                        matched_text=text[start:end],
                        source=display.source,
                        ref_index=display.ref_index,
                        table_index=display.table_index,
                        row_index=display.row_index,
                    )
                )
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
        self, plain_text: str, vocalized_text: str, source: str, match_index: int = 0
    ) -> dict:
        matches = self.locate_quote(plain_text)
        if not matches:
            return {
                "found": False,
                "before": "",
                "after": "",
                "matches": [],
                "error": "לא נמצא במסמך",
            }

        if match_index >= len(matches):
            match_index = 0

        match = matches[match_index]
        before = self._text_at_match(match)
        start, end = self._adjust_match_span(before, match.start, match.end)
        replacement = build_replacement_text(
            vocalized_text, source, plain_text
        )
        after = before[:start] + replacement + before[end:]
        partial = is_partial_match(match.matched_text, plain_text)

        return {
            "found": True,
            "before": before,
            "after": after,
            "matched_text": match.matched_text,
            "replacement_text": replacement,
            "is_partial": partial,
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
    ) -> dict:
        matches = self.locate_quote(plain_text)
        if not matches:
            return {
                "success": False,
                "error": "הציטוט לא נמצא במסמך — ייתכן הבדל בין הטקסט בטבלה ל-OCR",
            }

        if match_index >= len(matches):
            match_index = 0

        match = matches[match_index]
        replacement = build_replacement_text(
            vocalized_text, source, plain_text
        )
        applied = self._apply_replacement(match, replacement, quote_id)
        if not applied:
            return {"success": False, "error": "לא ניתן להחליף במיקום שנמצא"}

        self._invalidate_cache()
        self.dirty = True

        return {
            "success": True,
            "paragraph_index": match.paragraph_index,
            "dirty": True,
        }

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
        self, match: MatchLocation, replacement: str, quote_id: int
    ) -> bool:
        if match.source == "paragraph" and match.ref_index is not None:
            para = self.document.paragraphs[match.ref_index]
            original_text = para.text
            start, end = self._adjust_match_span(
                original_text, match.start, match.end
            )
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
            return self._replace_in_table_row(match, replacement, quote_id)

        return False

    def _replace_in_table_row(
        self, match: MatchLocation, replacement: str, quote_id: int
    ) -> bool:
        assert match.table_index is not None
        assert match.row_index is not None

        row = self.document.tables[match.table_index].rows[match.row_index]
        parts = self._table_row_parts(row)
        if not parts:
            return False

        offset = 0
        for cell_index, (cell, stripped) in enumerate(parts):
            if cell_index > 0:
                offset += 3
            cell_start = offset
            cell_end = offset + len(stripped)
            if cell_start <= match.start < cell_end:
                local_start = match.start - cell_start
                local_end = min(match.end - cell_start, len(stripped))
                cell_text = cell.text
                lead = cell_text.find(stripped)
                if lead < 0:
                    lead = 0
                abs_start = lead + local_start
                abs_end = lead + local_end
                abs_start, abs_end = self._adjust_match_span(cell_text, abs_start, abs_end)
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
        element = paragraph._element
        for child in list(element):
            if child.tag.endswith("r"):
                element.remove(child)
        paragraph.add_run(new_text)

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
