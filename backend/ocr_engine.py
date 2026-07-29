"""מנוע OCR: PDF סרוק → Word, עם checkpoint והמשך.

גישה: שליחת ה־PDF ישירות ל־Claude כ־document (ראייה מובנית), עמוד־עמוד,
עם מעבר אימות כפול לכל עמוד. אין תלות ב־Poppler/OpenCV.
"""

from __future__ import annotations

import base64
import io
import json
import re
import shutil
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from backend.ocr_settings import (
    MAX_PAGES_PER_RUN,
    cost_from_tokens,
    default_save_dir,
    ensure_anthropic_env,
    estimate_cost_pages,
    ocr_jobs_dir,
    ocr_model,
    ocr_provider,
)


def set_paragraph_rtl(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_pr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    p_pr.append(bidi)


def add_rtl_run(paragraph, text, font_name="David", font_size=13):
    run = paragraph.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(font_size)

    r_pr = run._r.get_or_add_rPr()

    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:cs"), font_name)
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_pr.append(r_fonts)

    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "he-IL")
    lang.set(qn("w:bidi"), "he-IL")
    r_pr.append(lang)

    rtl = OxmlElement("w:rtl")
    r_pr.append(rtl)
    return run


def build_docx(title: str, paragraphs: list[str], output_path: Path) -> Path:
    doc = Document()
    section = doc.sections[0]
    sect_pr = section._sectPr
    bidi_local = OxmlElement("w:bidi")
    bidi_local.set(qn("w:val"), "1")
    sect_pr.append(bidi_local)

    title_p = doc.add_paragraph()
    set_paragraph_rtl(title_p)
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_rtl_run(title_p, title, font_name="FrankRuehl", font_size=20).bold = True
    doc.add_paragraph()

    for text_block in paragraphs:
        if text_block and text_block.strip():
            p = doc.add_paragraph()
            set_paragraph_rtl(p)
            add_rtl_run(p, text_block, font_name="David", font_size=13)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def pdf_page_count(pdf_path: Path) -> int:
    from pypdf import PdfReader

    reader = PdfReader(str(pdf_path))
    return len(reader.pages)


def _pdf_page_to_base64(pdf_path: Path, page_number: int) -> str:
    """יוצר PDF של עמוד בודד (1-based) ומחזיר אותו כ־base64."""
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(str(pdf_path))
    writer = PdfWriter()
    writer.add_page(reader.pages[page_number - 1])
    buf = io.BytesIO()
    writer.write(buf)
    return base64.standard_b64encode(buf.getvalue()).decode("utf-8")


def _usage_tokens(message) -> tuple[int, int]:
    usage = getattr(message, "usage", None)
    if not usage:
        return 0, 0
    inp = int(getattr(usage, "input_tokens", 0) or 0)
    out = int(getattr(usage, "output_tokens", 0) or 0)
    return inp, out


def _message_text(message) -> str:
    if not getattr(message, "content", None):
        return ""
    return "".join(getattr(block, "text", "") for block in message.content).strip()


def _split_paragraphs(text: str) -> list[str]:
    """מפצל טקסט עמוד לפסקאות: הפרדה בשורה ריקה, איחוד שורות בתוך פסקה."""
    blocks = re.split(r"\n\s*\n", (text or "").strip())
    result: list[str] = []
    for block in blocks:
        joined = " ".join(
            line.strip() for line in block.splitlines() if line.strip()
        )
        joined = re.sub(r"[ \t]{2,}", " ", joined).strip()
        if joined:
            result.append(joined)
    return result


_PROMPT_EXTRACT = (
    "אתה מומחה מנוסה בפענוח וחילוץ טקסטים יהודיים עתיקים וקלאסיים ממסמכים סרוקים. "
    "לפניך עמוד אחד מתוך ספר יהודי סרוק. "
    "חלץ את כל הטקסט העברי המופיע בעמוד בצורה המדויקת ביותר ונאמנה למקור ב-100%. "
    "הקפד על הדברים הבאים:\n"
    "1. אל תשנה, אל תתקן ואל תשלים מילים לפי ההקשר או הזיכרון שלך. מה שכתוב הוא מה שיוצא.\n"
    "2. שמור על סימני הפיסוק המקוריים, כולל גרשיים, קיצורים וראשי תיבות בדיוק כפי שהם מופיעים.\n"
    "3. שמור על חלוקת הפסקאות המקורית: הפרד בין פסקאות בשורה ריקה אחת, "
    "והחזר כל פסקה כרצף אחד ללא מעברי שורה מלאכותיים בתוכה.\n"
    "4. התעלם ממספרי עמודים, כותרות רצות וסימני הערות שוליים שאינם חלק מהטקסט הרציף.\n"
    "5. אל תוסיף שום מילות פתיחה, הסבר או הערה משלך. החזר אך ורק את הטקסט שבעמוד."
)


def extract_and_verify_page(
    client, page_b64: str, model: str
) -> tuple[list[str], int, int]:
    """חילוץ + אימות של עמוד PDF יחיד. מחזיר (פסקאות, טוקני-קלט, טוקני-פלט)."""
    total_in = 0
    total_out = 0
    doc_block = {
        "type": "document",
        "source": {
            "type": "base64",
            "media_type": "application/pdf",
            "data": page_b64,
        },
    }

    message = client.messages.create(
        model=model,
        max_tokens=4096,
        thinking={"type": "disabled"},
        messages=[
            {
                "role": "user",
                "content": [doc_block, {"type": "text", "text": _PROMPT_EXTRACT}],
            }
        ],
    )
    initial_text = _message_text(message)
    inp, out = _usage_tokens(message)
    total_in += inp
    total_out += out

    prompt_verify = (
        "לפניך העמוד הסרוק המקורי, וטקסט שחולץ ממנו בשלב הקודם.\n\n"
        f'הטקסט שחולץ:\n"""\n{initial_text}\n"""\n\n'
        "השווה באופן קפדני בין העמוד המקורי לבין הטקסט שחולץ. "
        "חפש שגיאות זיהוי אותיות, השמטות של מילים או סימני פיסוק, ראשי תיבות שגויים, "
        "או פסקאות שאוחדו/פוצלו בטעות. תקן כך שהטקסט יהיה נאמן באופן מוחלט לעמוד, "
        "כולל שמירה על חלוקת הפסקאות (הפרדה בשורה ריקה בין פסקאות). "
        "אם הטקסט כבר מושלם ונאמן ב-100%, החזר אותו כפי שהוא.\n"
        "הנחיה החלטית: אל תכתוב שום הסבר, אל תפרט מה שינית ואל תוסיף הערות. "
        "החזר אך ורק את הטקסט הסופי והמתוקן."
    )
    verification_message = client.messages.create(
        model=model,
        max_tokens=4096,
        thinking={"type": "disabled"},
        messages=[
            {
                "role": "user",
                "content": [doc_block, {"type": "text", "text": prompt_verify}],
            }
        ],
    )
    final_text = _message_text(verification_message)
    inp, out = _usage_tokens(verification_message)
    total_in += inp
    total_out += out

    if not final_text:
        final_text = initial_text
    return _split_paragraphs(final_text), total_in, total_out


class OcrJobManager:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._cancel = threading.Event()

    def _job_dir(self, job_id: str) -> Path:
        return ocr_jobs_dir() / job_id

    def _state_path(self, job_id: str) -> Path:
        return self._job_dir(job_id) / "state.json"

    def load_state(self, job_id: str) -> dict[str, Any] | None:
        path = self._state_path(job_id)
        if not path.exists():
            return None
        return json.loads(path.read_text(encoding="utf-8"))

    def save_state(self, state: dict[str, Any]) -> None:
        job_id = state["job_id"]
        path = self._state_path(job_id)
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(
            json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        tmp.replace(path)

    def list_jobs(self) -> list[dict[str, Any]]:
        jobs: list[dict[str, Any]] = []
        root = ocr_jobs_dir()
        if not root.exists():
            return jobs
        for folder in sorted(
            root.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True
        ):
            if not folder.is_dir():
                continue
            state = self.load_state(folder.name)
            if state:
                jobs.append(self._public_state(state))
        return jobs

    def latest_notice_job(self) -> dict[str, Any] | None:
        for job in self.list_jobs():
            if job.get("status") in ("completed", "paused", "error", "running"):
                return job
        return None

    def _public_state(self, state: dict[str, Any]) -> dict[str, Any]:
        done = int(state.get("done_pages") or 0)
        total = int(state.get("total_pages") or 0)
        return {
            "job_id": state.get("job_id"),
            "pdf_name": state.get("pdf_name"),
            "title": state.get("title"),
            "page_start": state.get("page_start"),
            "page_end": state.get("page_end"),
            "status": state.get("status"),
            # מדד ההתקדמות הוא לפי עמודים (שדות ה־paragraphs נשמרים לתאימות UI)
            "done_pages": done,
            "total_pages": total,
            "done_paragraphs": done,
            "total_paragraphs": total,
            "paragraph_count": len(state.get("paragraphs") or []),
            "message": state.get("message", ""),
            "error": state.get("error", ""),
            "estimated_cost_usd": state.get("estimated_cost_usd"),
            "actual_cost_usd": state.get("actual_cost_usd"),
            "input_tokens": state.get("input_tokens", 0),
            "output_tokens": state.get("output_tokens", 0),
            "default_save_path": state.get("default_save_path", ""),
            "output_filename": state.get("output_filename", ""),
            "has_output": bool(
                state.get("default_save_path")
                and Path(state["default_save_path"]).exists()
            ),
            "provider": state.get("provider"),
            "model": state.get("model"),
            "updated_at": state.get("updated_at"),
        }

    def get_status(self, job_id: str) -> dict[str, Any]:
        state = self.load_state(job_id)
        if not state:
            raise FileNotFoundError("משימת OCR לא נמצאה")
        return self._public_state(state)

    def output_path(self, job_id: str) -> Path:
        state = self.load_state(job_id)
        if not state:
            raise FileNotFoundError("משימת OCR לא נמצאה")
        path = Path(state.get("default_save_path") or "")
        if not path.exists():
            partial = self._job_dir(job_id) / "partial.docx"
            if partial.exists():
                return partial
            raise FileNotFoundError("קובץ Word עדיין לא נוצר")
        return path

    def create_job(
        self,
        pdf_path: Path,
        pdf_name: str,
        page_start: int,
        page_end: int,
        output_base: str | None = None,
        output_dir: Path | None = None,
    ) -> dict[str, Any]:
        if ocr_provider() != "anthropic":
            raise ValueError(
                f"ספק OCR «{ocr_provider()}» עדיין לא נתמך. השתמשי ב־OCR_PROVIDER=anthropic"
            )
        ensure_anthropic_env()

        total_pages = pdf_page_count(pdf_path)
        if total_pages < 1:
            raise ValueError("לא ניתן לקרוא עמודים מה־PDF")

        page_start = max(1, int(page_start))
        page_end = min(int(page_end), total_pages)
        if page_end < page_start:
            raise ValueError("טווח עמודים לא תקין")
        pages_in_run = page_end - page_start + 1
        if pages_in_run > MAX_PAGES_PER_RUN:
            raise ValueError(f"מקסימום {MAX_PAGES_PER_RUN} עמודים לריצה")

        with self._lock:
            if self._thread and self._thread.is_alive():
                raise RuntimeError("כבר רצה המרת OCR — המתיני לסיום או חידשי את הדף")

            job_id = (
                datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8]
            )
            job_dir = self._job_dir(job_id)
            job_dir.mkdir(parents=True, exist_ok=True)
            stored_pdf = job_dir / "source.pdf"
            shutil.copy2(pdf_path, stored_pdf)

            from backend.project_store import resolve_output_base

            title = resolve_output_base(output_base, Path(pdf_name).stem)
            stamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
            output_filename = f"{title}.docx"
            save_dir = Path(output_dir) if output_dir else default_save_dir()
            save_dir.mkdir(parents=True, exist_ok=True)
            default_path = save_dir / output_filename
            if default_path.exists():
                output_filename = f"{title}_OCR_{stamp}.docx"
                default_path = save_dir / output_filename

            state: dict[str, Any] = {
                "job_id": job_id,
                "pdf_name": pdf_name,
                "title": title,
                "page_start": page_start,
                "page_end": page_end,
                "pdf_total_pages": total_pages,
                "total_pages": pages_in_run,
                "done_pages": 0,
                "status": "queued",
                "message": "ממתין להתחלה",
                "error": "",
                "paragraphs": [],
                "input_tokens": 0,
                "output_tokens": 0,
                "estimated_cost_usd": round(estimate_cost_pages(pages_in_run), 4),
                "actual_cost_usd": 0.0,
                "default_save_path": str(default_path),
                "output_filename": output_filename,
                "provider": ocr_provider(),
                "model": ocr_model(),
                "created_at": datetime.now().isoformat(timespec="seconds"),
                "updated_at": datetime.now().isoformat(timespec="seconds"),
            }
            self.save_state(state)
            self._cancel.clear()
            self._thread = threading.Thread(
                target=self._run_job, args=(job_id,), daemon=True
            )
            self._thread.start()
            return self._public_state(state)

    def resume_job(self, job_id: str) -> dict[str, Any]:
        ensure_anthropic_env()
        state = self.load_state(job_id)
        if not state:
            raise FileNotFoundError("משימת OCR לא נמצאה")
        if state.get("status") == "completed":
            return self._public_state(state)
        if state.get("status") == "running":
            return self._public_state(state)

        with self._lock:
            if self._thread and self._thread.is_alive():
                raise RuntimeError("כבר רצה המרת OCR אחרת")
            state["status"] = "queued"
            state["message"] = "ממשיך מהמקום שנעצר"
            state["error"] = ""
            state["updated_at"] = datetime.now().isoformat(timespec="seconds")
            self.save_state(state)
            self._cancel.clear()
            self._thread = threading.Thread(
                target=self._run_job, args=(job_id,), daemon=True
            )
            self._thread.start()
            return self._public_state(state)

    def _run_job(self, job_id: str) -> None:
        import anthropic

        state = self.load_state(job_id)
        if not state:
            return

        job_dir = self._job_dir(job_id)
        pdf_path = job_dir / "source.pdf"

        try:
            page_start = int(state["page_start"])
            page_end = int(state["page_end"])
            total_pages = page_end - page_start + 1
            state["total_pages"] = total_pages
            state["status"] = "running"
            state["message"] = "מתחיל חילוץ מדויק מה־PDF…"
            state["updated_at"] = datetime.now().isoformat(timespec="seconds")
            self.save_state(state)

            client = anthropic.Anthropic()
            model = state.get("model") or ocr_model()
            paragraphs: list[str] = list(state.get("paragraphs") or [])
            done_pages = int(state.get("done_pages") or 0)

            for offset in range(done_pages, total_pages):
                if self._cancel.is_set():
                    state["status"] = "paused"
                    state["message"] = f"נעצר בעמוד {offset}/{total_pages}"
                    state["updated_at"] = datetime.now().isoformat(timespec="seconds")
                    self.save_state(state)
                    self._write_partial(state, paragraphs)
                    return

                page_number = page_start + offset
                state["message"] = (
                    f"מעבד עמוד {offset + 1} מתוך {total_pages} "
                    f"(עמוד {page_number} ב־PDF)…"
                )
                state["updated_at"] = datetime.now().isoformat(timespec="seconds")
                self.save_state(state)

                try:
                    page_b64 = _pdf_page_to_base64(pdf_path, page_number)
                    page_paragraphs, tin, tout = extract_and_verify_page(
                        client, page_b64, model
                    )
                    paragraphs.extend(page_paragraphs)
                    state["input_tokens"] = int(state.get("input_tokens") or 0) + tin
                    state["output_tokens"] = int(state.get("output_tokens") or 0) + tout
                    state["actual_cost_usd"] = round(
                        cost_from_tokens(
                            int(state["input_tokens"]), int(state["output_tokens"])
                        ),
                        4,
                    )
                except Exception as e:  # noqa: BLE001
                    paragraphs.append(f"[שגיאה בחילוץ עמוד {page_number}: {e}]")

                done_pages = offset + 1
                state["done_pages"] = done_pages
                state["paragraphs"] = paragraphs
                state["updated_at"] = datetime.now().isoformat(timespec="seconds")
                self.save_state(state)
                self._write_partial(state, paragraphs)

            out_path = Path(state["default_save_path"])
            build_docx(state["title"], paragraphs, out_path)
            build_docx(state["title"], paragraphs, job_dir / "result.docx")

            state["status"] = "completed"
            state["message"] = (
                "הקובץ נוצר בהצלחה. שימו לב לשמור אותו. "
                f"עלות בפועל: כ־${state.get('actual_cost_usd', 0):.2f}"
            )
            state["updated_at"] = datetime.now().isoformat(timespec="seconds")
            self.save_state(state)
        except Exception as e:  # noqa: BLE001
            state = self.load_state(job_id) or state
            state["status"] = "error"
            state["error"] = str(e)
            state["message"] = f"שגיאה: {e}"
            state["updated_at"] = datetime.now().isoformat(timespec="seconds")
            try:
                paragraphs = list(state.get("paragraphs") or [])
                if paragraphs:
                    self._write_partial(state, paragraphs)
            except Exception:  # noqa: BLE001
                pass
            self.save_state(state)

    def _write_partial(self, state: dict[str, Any], paragraphs: list[str]) -> None:
        job_dir = self._job_dir(state["job_id"])
        partial = job_dir / "partial.docx"
        build_docx(state.get("title") or "מסמך", paragraphs, partial)
        default_path = Path(state.get("default_save_path") or "")
        if default_path:
            default_path = default_path.with_name(
                default_path.stem + "_חלקי" + default_path.suffix
            )
            try:
                build_docx(state.get("title") or "מסמך", paragraphs, default_path)
                state["partial_save_path"] = str(default_path)
            except Exception:  # noqa: BLE001
                pass


ocr_manager = OcrJobManager()
