from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, RedirectResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from backend.docx_handler import DocxHandler
from backend.ocr_engine import ocr_manager, pdf_page_count
from backend.ocr_settings import (
    MAX_PAGES_PER_RUN,
    default_save_dir,
    estimate_cost_pages,
    ocr_api_key,
    ocr_model,
    ocr_provider,
)
from backend.project_store import (
    current_project,
    find_related,
    list_chapter_pdfs,
    list_projects_under_suggested,
    open_or_create_under_suggested,
    open_project,
    resolve_output_base,
    resolve_project_root,
    suggested_root,
)
from backend.quotes_loader import Quote, load_quotes
from backend.session_manager import (
    SESSION_HEADER,
    SessionProxy,
    SessionStore,
    parse_session_id,
    reset_current_session,
    set_current_session,
)
from backend.source_extractor import extract_sources, write_sources_xlsx
from backend.tts_engine import (
    synthesize_mp3,
    tts_configured,
    tts_model,
    tts_voice,
)

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
FRONTEND_DIR = ROOT / "frontend"

DATA_DIR.mkdir(exist_ok=True)

app = FastAPI(title="חידוש ספרות קודש")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=[SESSION_HEADER],
)

session_store = SessionStore(DATA_DIR / "sessions")
session = SessionProxy()


class SessionASGIMiddleware:
    """ASGI טהור — משייך /api לסשן לפי X-Session-Id (בלי באגי BaseHTTPMiddleware)."""

    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return

        path = scope.get("path") or ""
        if not path.startswith("/api"):
            await self.app(scope, receive, send)
            return

        headers = {
            k.decode("latin-1").lower(): v.decode("latin-1")
            for k, v in scope.get("headers") or []
        }
        raw = headers.get(SESSION_HEADER.lower())
        state = session_store.get_or_create(parse_session_id(raw))
        token = set_current_session(state)

        status_headers_holder: dict[str, list] = {"headers": None}

        async def send_wrapper(message):
            if message["type"] == "http.response.start":
                raw_headers = list(message.get("headers") or [])
                # הסר כפילויות ישנות של הכותרת
                raw_headers = [
                    (k, v)
                    for k, v in raw_headers
                    if k.decode("latin-1").lower() != SESSION_HEADER.lower()
                ]
                override = None
                # request.state לא זמין כאן בקלות — משתמשים תמיד ב-state.session_id
                # (new_session מעדכן דרך כותרת בתשובה מהראוטר + כאן)
                sid = state.session_id
                for k, v in raw_headers:
                    if k.decode("latin-1").lower() == "x-session-override":
                        override = v.decode("latin-1")
                if override:
                    sid = override
                    raw_headers = [
                        (k, v)
                        for k, v in raw_headers
                        if k.decode("latin-1").lower() != "x-session-override"
                    ]
                raw_headers.append(
                    (SESSION_HEADER.lower().encode("latin-1"), sid.encode("latin-1"))
                )
                message = {**message, "headers": raw_headers}
                status_headers_holder["headers"] = raw_headers
            await send(message)

        try:
            await self.app(scope, receive, send_wrapper)
        finally:
            reset_current_session(token)


app.add_middleware(SessionASGIMiddleware)

class LocateRequest(BaseModel):
    quote_id: int


class PreviewRequest(BaseModel):
    quote_id: int
    match_index: int = 0
    paragraph_index: int | None = None
    start: int | None = None
    end: int | None = None


class ReplaceRequest(BaseModel):
    quote_id: int
    match_index: int = 0
    paragraph_index: int | None = None
    start: int | None = None
    end: int | None = None
    use_niqqud: bool = True


class SkipRequest(BaseModel):
    quote_id: int


class EditParagraphRequest(BaseModel):
    paragraph_index: int
    text: str


class MergeParagraphRequest(BaseModel):
    paragraph_index: int
    first_text: str | None = None
    second_text: str | None = None


class SplitParagraphRequest(BaseModel):
    paragraph_index: int
    offset: int
    text: str | None = None


class OcrStartRequest(BaseModel):
    page_start: int = Field(default=1, ge=1)
    page_end: int = Field(default=MAX_PAGES_PER_RUN, ge=1)
    chapter_title: str | None = None


class OcrResumeRequest(BaseModel):
    job_id: str


class TtsSpeakRequest(BaseModel):
    text: str = Field(..., min_length=1)


class ProjectOpenRequest(BaseModel):
    path: str | None = None
    book_name: str | None = None


class ProjectLoadChapterRequest(BaseModel):
    base: str


class SourcesExtractRequest(BaseModel):
    chapter_title: str | None = None


def _get_quote(quote_id: int) -> Quote:
    for q in session.quotes:
        if q.id == quote_id:
            return q
    raise HTTPException(status_code=404, detail="ציטוט לא נמצא")


def _require_docx() -> None:
    if not session.docx_handler:
        raise HTTPException(status_code=400, detail="יש לטעון קובץ Word תחילה")


def _require_quotes() -> None:
    if not session.quotes:
        raise HTTPException(status_code=400, detail="יש לטעון קובץ ציטוטים תחילה")


def _require_session() -> None:
    """Word נדרש לפעולות על המסמך."""
    _require_docx()


HISTORY_DIR_NAME = "history"
# מרווח מינימלי בין גיבויים מתוארכים
HISTORY_INTERVAL_SECONDS = 180
HISTORY_MAX_FILES = 60


def _snapshot_history() -> None:
    """גיבוי מתוארך של המסמך בתיקיית הסשן — כדי שתמיד אפשר לחזור אחורה."""
    handler = session.docx_handler
    docx_path = session.docx_path
    if handler is None or docx_path is None or not docx_path.exists():
        return

    try:
        history_dir = _session_dir() / HISTORY_DIR_NAME
        history_dir.mkdir(parents=True, exist_ok=True)

        existing = sorted(
            history_dir.glob("*.docx"), key=lambda p: p.stat().st_mtime, reverse=True
        )
        now = datetime.now()
        if existing:
            age = now.timestamp() - existing[0].stat().st_mtime
            if age < HISTORY_INTERVAL_SECONDS:
                return

        stamp = now.strftime("%Y%m%d_%H%M%S")
        target = history_dir / f"{docx_path.stem}__{stamp}.docx"
        shutil.copy2(docx_path, target)
        # copy2 משמר את זמן הקובץ המקורי; לגיבוי דרוש זמן היצירה בפועל,
        # אחרת אחרי הפסקה ארוכה עלולים להיווצר כמה גיבויים ברצף.
        target.touch()

        # שומרים רק את הגיבויים האחרונים
        for old in existing[HISTORY_MAX_FILES - 1 :]:
            try:
                old.unlink()
            except OSError:
                pass
    except Exception:
        pass


def _autosave() -> None:
    """שומר עותק עבודה לדיסק אחרי כל שינוי — עמידות מפני אתחול שרת."""
    handler = session.docx_handler
    if handler is None:
        raise HTTPException(status_code=400, detail="יש לטעון קובץ Word תחילה")

    # שומרים את הגרסה הקודמת לפני הדריסה, כדי שה-history יהיה שימושי לשחזור.
    _snapshot_history()
    try:
        persisted = handler.persist_to_disk()
    except Exception:
        persisted = False
    if not persisted:
        # אסור להחזיר הצלחה על שינוי שנשאר רק בזיכרון.
        raise HTTPException(
            status_code=500,
            detail="השינוי בוצע, אך שמירת החירום לדיסק נכשלה. אין לסגור את התוכנה; נסי לשמור שוב.",
        )


def _session_dir() -> Path:
    return session_store.dir_for(session.session_id)


def _quotes_summary(quotes: list[Quote]) -> dict:
    ready_count = sum(1 for q in quotes if not q.replace_error)
    return {
        "quote_count": len(quotes),
        "ready_count": ready_count,
        "invalid_count": len(quotes) - ready_count,
        "quotes": [q.to_dict() for q in quotes],
    }


@app.post("/api/load-docx")
async def load_docx(docx: UploadFile = File(...)):
    """טעינת Word בלבד — לא מוחקת ציטוטים או PDF קיימים."""
    session_dir = _session_dir()
    filename = docx.filename or "document.docx"
    docx_path = session_dir / filename

    if (
        session.docx_path
        and session.docx_path.exists()
        and session.docx_path.resolve() != docx_path.resolve()
    ):
        try:
            session.docx_path.unlink()
        except OSError:
            pass

    with open(docx_path, "wb") as f:
        shutil.copyfileobj(docx.file, f)

    try:
        handler = DocxHandler(docx_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e

    session.docx_path = docx_path
    session.docx_handler = handler
    paragraphs = handler.get_paragraphs()

    return {
        "success": True,
        "docx_name": docx_path.name,
        "paragraph_count": len(paragraphs),
        "paragraphs": [
            {"index": p.index, "text": p.text, "source": p.source} for p in paragraphs
        ],
        "has_quotes": bool(session.quotes),
        "has_pdf": bool(session.pdf_path and session.pdf_path.exists()),
        "pdf_name": session.pdf_path.name if session.pdf_path else "",
        **(
            {
                "quotes_name": session.quotes_path.name if session.quotes_path else "",
                **_quotes_summary(session.quotes),
            }
            if session.quotes
            else {"quote_count": 0, "ready_count": 0, "invalid_count": 0, "quotes": []}
        ),
    }


@app.post("/api/load-quotes")
async def load_quotes_only(quotes_file: UploadFile = File(...)):
    """טעינת Excel/CSV בלבד — לא מוחקת Word או PDF קיימים."""
    session_dir = _session_dir()
    filename = quotes_file.filename or "quotes.xlsx"
    quotes_path = session_dir / filename

    if (
        session.quotes_path
        and session.quotes_path.exists()
        and session.quotes_path.resolve() != quotes_path.resolve()
    ):
        try:
            session.quotes_path.unlink()
        except OSError:
            pass

    with open(quotes_path, "wb") as f:
        shutil.copyfileobj(quotes_file.file, f)

    try:
        quotes = load_quotes(quotes_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e

    session.quotes_path = quotes_path
    session.quotes = quotes
    summary = _quotes_summary(quotes)

    return {
        "success": True,
        "quotes_name": quotes_path.name,
        "has_docx": bool(session.docx_handler),
        "docx_name": session.docx_path.name if session.docx_path else "",
        "has_pdf": bool(session.pdf_path and session.pdf_path.exists()),
        **summary,
    }


@app.post("/api/load")
async def load_files(
    docx: UploadFile = File(...),
    quotes_file: UploadFile = File(...),
):
    """תאימות לאחור: טוען Word + ציטוטים יחד."""
    docx_result = await load_docx(docx)
    quotes_result = await load_quotes_only(quotes_file)
    return {
        "success": True,
        "docx_name": docx_result["docx_name"],
        "quotes_name": quotes_result["quotes_name"],
        "quote_count": quotes_result["quote_count"],
        "ready_count": quotes_result["ready_count"],
        "invalid_count": quotes_result["invalid_count"],
        "paragraph_count": docx_result["paragraph_count"],
        "paragraphs": docx_result["paragraphs"],
        "quotes": quotes_result["quotes"],
        "has_pdf": bool(session.pdf_path and session.pdf_path.exists()),
        "pdf_name": session.pdf_path.name if session.pdf_path else "",
    }


@app.get("/api/document")
def get_document():
    _require_docx()
    assert session.docx_handler
    paragraphs = session.docx_handler.get_paragraphs()
    return {
        "paragraphs": [{"index": p.index, "text": p.text, "source": p.source} for p in paragraphs],
    }


@app.get("/api/quotes")
def get_quotes():
    _require_quotes()
    return {"quotes": [q.to_dict() for q in session.quotes]}


@app.post("/api/locate")
def locate_quote(req: LocateRequest):
    _require_docx()
    _require_quotes()
    assert session.docx_handler
    quote = _get_quote(req.quote_id)
    matches = session.docx_handler.locate_quote(quote.plain_text)
    return {
        "quote_id": quote.id,
        "found": len(matches) > 0,
        "total_matches": len(matches),
        "plain_text": quote.plain_text,
        "matches": [
            {
                "paragraph_index": m.paragraph_index,
                "start": m.start,
                "end": m.end,
                "matched_text": m.matched_text,
            }
            for m in matches
        ],
        "proposal": (
            {
                "paragraph_index": matches[0].paragraph_index,
                "start": matches[0].start,
                "end": matches[0].end,
                "matched_text": matches[0].matched_text,
            }
            if matches
            else None
        ),
    }


@app.post("/api/preview")
def preview_replace(req: PreviewRequest):
    _require_docx()
    _require_quotes()
    assert session.docx_handler
    quote = _get_quote(req.quote_id)
    result = session.docx_handler.preview_replace(
        quote.plain_text,
        quote.vocalized_text,
        quote.source,
        req.match_index,
        paragraph_index=req.paragraph_index,
        start=req.start,
        end=req.end,
    )
    result["quote_id"] = quote.id
    return result


@app.post("/api/replace")
def replace_quote(req: ReplaceRequest):
    _require_docx()
    _require_quotes()
    assert session.docx_handler
    quote = _get_quote(req.quote_id)
    result = session.docx_handler.replace_quote(
        quote.id,
        quote.plain_text,
        quote.vocalized_text,
        quote.source,
        req.match_index,
        paragraph_index=req.paragraph_index,
        start=req.start,
        end=req.end,
        use_niqqud=req.use_niqqud,
    )
    if result.get("success"):
        quote.status = "הוחלף"
        _autosave()
    return result


@app.post("/api/skip")
def skip_quote(req: SkipRequest):
    _require_quotes()
    quote = _get_quote(req.quote_id)
    quote.status = "דולג"
    return {"success": True, "quote_id": quote.id, "status": quote.status}


@app.post("/api/edit-paragraph")
def edit_paragraph(req: EditParagraphRequest):
    _require_session()
    assert session.docx_handler
    result = session.docx_handler.update_paragraph_text(
        req.paragraph_index, req.text
    )
    if not result.get("success"):
        raise HTTPException(status_code=400, detail=result.get("error", "שגיאה"))
    if result.get("changed"):
        _autosave()
    return result


@app.post("/api/merge-paragraph")
def merge_paragraph(req: MergeParagraphRequest):
    _require_docx()
    assert session.docx_handler
    result = session.docx_handler.merge_with_next(
        req.paragraph_index,
        first_text=req.first_text,
        second_text=req.second_text,
    )
    if not result.get("success"):
        raise HTTPException(status_code=400, detail=result.get("error", "שגיאה"))
    _autosave()
    return result


@app.post("/api/split-paragraph")
def split_paragraph(req: SplitParagraphRequest):
    _require_docx()
    assert session.docx_handler
    result = session.docx_handler.split_paragraph(
        req.paragraph_index,
        req.offset,
        text=req.text,
    )
    if not result.get("success"):
        raise HTTPException(status_code=400, detail=result.get("error", "שגיאה"))
    _autosave()
    return result


@app.post("/api/undo")
def undo_last():
    _require_session()
    assert session.docx_handler
    result = session.docx_handler.undo_last()
    if result.get("success"):
        quote_id = result["quote_id"]
        for q in session.quotes:
            if q.id == quote_id:
                q.status = "ממתין"
                break
        _autosave()
    return result


@app.post("/api/save")
def save_document():
    _require_session()
    assert session.docx_handler
    result = session.docx_handler.save()
    return result


@app.get("/api/download")
def download_document():
    _require_session()
    assert session.docx_path
    filename = session.docx_path.name
    return FileResponse(
        path=str(session.docx_path),
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.get("/api/status")
def session_status():
    return {
        "session_id": session.session_id,
        "active_sessions": session_store.count(),
        "has_docx": bool(session.docx_handler),
        "has_quotes": bool(session.quotes),
        "dirty": bool(session.docx_handler and session.docx_handler.dirty),
        "docx_name": session.docx_path.name if session.docx_path else "",
        "quotes_name": session.quotes_path.name if session.quotes_path else "",
        "has_pdf": bool(session.pdf_path and session.pdf_path.exists()),
        "pdf_name": session.pdf_path.name if session.pdf_path else "",
    }


@app.post("/api/session/new")
def new_session():
    """יוצר סשן חדש במפורש (שימושי לפתיחת חלון עבודה נוסף)."""
    state = session_store.get_or_create(None)
    return JSONResponse(
        {
            "success": True,
            "session_id": state.session_id,
            "active_sessions": session_store.count(),
        },
        headers={"X-Session-Override": state.session_id},
    )


@app.get("/api/session")
def get_session_info():
    return {
        "session_id": session.session_id,
        "active_sessions": session_store.count(),
    }


@app.post("/api/pdf")
async def upload_pdf(pdf: UploadFile = File(...)):
    session_dir = _session_dir()

    if session.pdf_path and session.pdf_path.exists():
        try:
            session.pdf_path.unlink()
        except OSError:
            pass

    filename = pdf.filename or "scan.pdf"
    if not filename.lower().endswith(".pdf"):
        filename = f"{filename}.pdf"
    pdf_path = session_dir / filename

    with open(pdf_path, "wb") as f:
        shutil.copyfileobj(pdf.file, f)

    session.pdf_path = pdf_path
    return {"success": True, "pdf_name": pdf_path.name}


@app.get("/api/pdf")
def get_pdf():
    if not session.pdf_path or not session.pdf_path.exists():
        raise HTTPException(status_code=404, detail="לא נטען קובץ PDF")
    return FileResponse(
        path=str(session.pdf_path),
        filename=session.pdf_path.name,
        media_type="application/pdf",
    )


@app.delete("/api/pdf")
def clear_pdf():
    if session.pdf_path and session.pdf_path.exists():
        try:
            session.pdf_path.unlink()
        except OSError:
            pass
    session.pdf_path = None
    return {"success": True}


@app.get("/api/ocr/config")
def ocr_config():
    save_dir = default_save_dir()
    proj = current_project()
    return {
        "provider": ocr_provider(),
        "model": ocr_model(),
        "has_api_key": bool(ocr_api_key()),
        "max_pages": MAX_PAGES_PER_RUN,
        "default_save_dir": str(save_dir),
        "notice_job": ocr_manager.latest_notice_job(),
        "jobs": ocr_manager.list_jobs()[:8],
        "project": proj,
        "suggested_root": str(suggested_root()),
    }


@app.get("/api/project/status")
def project_status():
    proj = current_project()
    return {
        "has_project": bool(proj),
        "project": proj,
        "suggested_root": str(suggested_root()),
        "chapters": list_chapter_pdfs() if proj else [],
        "existing_projects": list_projects_under_suggested(),
    }


@app.post("/api/project/open")
def project_open(req: ProjectOpenRequest):
    try:
        if req.path and req.path.strip():
            root = resolve_project_root(Path(req.path.strip()))
            if not root.exists():
                root.mkdir(parents=True, exist_ok=True)
            proj = open_project(root, book_name=(req.book_name or root.name))
        else:
            name = (req.book_name or "").strip() or "ספר_חדש"
            proj = open_or_create_under_suggested(name)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    return {
        "success": True,
        "project": proj,
        "chapters": list_chapter_pdfs(),
        "existing_projects": list_projects_under_suggested(),
    }


@app.post("/api/project/browse")
def project_browse():
    """חלון בחירת תיקייה מקומי (tkinter) — מתאים לאפליקציה על localhost."""
    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"לא ניתן לפתוח חלון בחירת תיקייה: {e}",
        ) from e

    initial = str(get_last_or_suggested())
    try:
        root_win = tk.Tk()
        root_win.withdraw()
        root_win.attributes("-topmost", True)
        chosen = filedialog.askdirectory(
            title="בחרי תיקיית פרויקט ספר",
            initialdir=initial,
        )
        root_win.destroy()
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"בחירת תיקייה נכשלה: {e}",
        ) from e

    if not chosen:
        return {"success": False, "cancelled": True}

    try:
        proj = open_project(Path(chosen))
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    return {
        "success": True,
        "project": proj,
        "chapters": list_chapter_pdfs(),
        "existing_projects": list_projects_under_suggested(),
    }


def get_last_or_suggested() -> Path:
    from backend.project_store import get_last_project_root

    last = get_last_project_root()
    return last if last else suggested_root()


@app.get("/api/project/chapters")
def project_chapters():
    if not current_project():
        raise HTTPException(status_code=400, detail="אין פרויקט פתוח")
    return {"chapters": list_chapter_pdfs()}


@app.get("/api/project/related")
def project_related(base: str):
    if not base.strip():
        raise HTTPException(status_code=400, detail="חסר שם פרק")
    return find_related(base.strip())


@app.post("/api/project/load-chapter")
async def project_load_chapter(req: ProjectLoadChapterRequest):
    """טוען לסשן PDF/Word/Excel עם אותו בסיס־שם אם קיימים.

    קבצים שלא נמצאו לפרק החדש — מנוקים מהסשן (לא משאירים פרק קודם).
    """
    related = find_related(req.base)
    loaded = {"pdf": False, "word": False, "excel": False, "base": related["base"]}

    if related.get("pdf"):
        pdf_src = Path(related["pdf"])
        session_dir = _session_dir()
        dest = session_dir / pdf_src.name
        shutil.copy2(pdf_src, dest)
        session.pdf_path = dest
        loaded["pdf"] = True
        loaded["pdf_name"] = dest.name
    else:
        session.pdf_path = None

    word_payload = None
    if related.get("word"):
        word_src = Path(related["word"])
        session_dir = _session_dir()
        dest = session_dir / word_src.name
        shutil.copy2(word_src, dest)
        try:
            handler = DocxHandler(dest)
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Word: {e}") from e
        session.docx_path = dest
        session.docx_handler = handler
        loaded["word"] = True
        loaded["docx_name"] = dest.name
        paragraphs = handler.get_paragraphs()
        word_payload = {
            "paragraph_count": len(paragraphs),
            "paragraphs": [
                {"index": p.index, "text": p.text, "source": p.source}
                for p in paragraphs
            ],
        }
    else:
        session.docx_path = None
        session.docx_handler = None

    quotes_payload = None
    if related.get("excel"):
        excel_src = Path(related["excel"])
        session_dir = _session_dir()
        dest = session_dir / excel_src.name
        shutil.copy2(excel_src, dest)
        try:
            quotes = load_quotes(dest)
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Excel: {e}") from e
        session.quotes_path = dest
        session.quotes = quotes
        loaded["excel"] = True
        loaded["quotes_name"] = dest.name
        quotes_payload = _quotes_summary(quotes)
    else:
        session.quotes_path = None
        session.quotes = []

    return {
        "success": True,
        "loaded": loaded,
        "related": related,
        "word": word_payload,
        "quotes": quotes_payload,
    }


@app.post("/api/project/upload-chapter-pdf")
async def project_upload_chapter_pdf(
    pdf: UploadFile = File(...),
    chapter_title: str | None = Form(None),
):
    """שומר PDF לתיקיית הפרקים בפרויקט ומעלה לסשן."""
    proj = current_project()
    if not proj:
        raise HTTPException(status_code=400, detail="יש לפתוח פרויקט תחילה")
    pdf_dir = Path(proj["folders"]["pdf"])
    base = resolve_output_base(chapter_title, Path(pdf.filename or "chapter").stem)
    dest = pdf_dir / f"{base}.pdf"
    with open(dest, "wb") as f:
        shutil.copyfileobj(pdf.file, f)

    session_dir = _session_dir()
    session_dest = session_dir / dest.name
    shutil.copy2(dest, session_dest)
    session.pdf_path = session_dest
    return {
        "success": True,
        "base": base,
        "pdf_name": dest.name,
        "path": str(dest),
        "chapters": list_chapter_pdfs(),
    }


@app.get("/api/ocr/pdf-info")
def ocr_pdf_info():
    if not session.pdf_path or not session.pdf_path.exists():
        raise HTTPException(status_code=400, detail="יש להעלות PDF תחילה")
    try:
        pages = pdf_page_count(session.pdf_path)
    except Exception as e:
        raise HTTPException(
            status_code=400,
            detail=f"לא ניתן לקרוא את ה־PDF: {e}",
        ) from e
    end = min(MAX_PAGES_PER_RUN, pages)
    return {
        "pdf_name": session.pdf_path.name,
        "page_count": pages,
        "default_page_start": 1,
        "default_page_end": end,
        "max_pages": MAX_PAGES_PER_RUN,
        "estimated_cost_note": "העלות הסופית תלויה במספר הפסקאות שיזוהו",
    }


@app.post("/api/ocr/estimate")
def ocr_estimate(req: OcrStartRequest):
    """אומדן לפני הרצה — לפי מספר עמודים (חילוץ + אימות לכל עמוד)."""
    pages = max(0, req.page_end - req.page_start + 1)
    return {
        "page_start": req.page_start,
        "page_end": req.page_end,
        "pages": pages,
        "estimated_cost_usd": round(estimate_cost_pages(pages), 2),
        "time_note": "הפעולה עשויה להימשך מספר דקות",
    }


@app.post("/api/ocr/start")
def ocr_start(req: OcrStartRequest):
    if not session.pdf_path or not session.pdf_path.exists():
        raise HTTPException(status_code=400, detail="יש להעלות PDF תחילה")
    if req.page_end - req.page_start + 1 > MAX_PAGES_PER_RUN:
        raise HTTPException(
            status_code=400,
            detail=f"מקסימום {MAX_PAGES_PER_RUN} עמודים לריצה",
        )
    proj = current_project()
    output_dir = Path(proj["folders"]["word"]) if proj else default_save_dir()
    output_base = resolve_output_base(
        req.chapter_title, Path(session.pdf_path.name).stem
    )
    try:
        job = ocr_manager.create_job(
            session.pdf_path,
            session.pdf_path.name,
            req.page_start,
            req.page_end,
            output_base=output_base,
            output_dir=output_dir,
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    except RuntimeError as e:
        raise HTTPException(status_code=409, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e)) from e
    return {"success": True, "job": job}


@app.post("/api/ocr/resume")
def ocr_resume(req: OcrResumeRequest):
    try:
        job = ocr_manager.resume_job(req.job_id)
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e)) from e
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    except RuntimeError as e:
        raise HTTPException(status_code=409, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e)) from e
    return {"success": True, "job": job}


@app.get("/api/ocr/status/{job_id}")
def ocr_status(job_id: str):
    try:
        return ocr_manager.get_status(job_id)
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e)) from e


@app.get("/api/ocr/download/{job_id}")
def ocr_download(job_id: str):
    try:
        path = ocr_manager.output_path(job_id)
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e)) from e
    return FileResponse(
        path=str(path),
        filename=path.name,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


def _session_docx_text() -> str:
    assert session.docx_handler
    return "\n".join(
        p.text for p in session.docx_handler.get_paragraphs() if p.text.strip()
    )


def _run_source_extraction(
    text: str, chapter_title: str | None, fallback_stem: str
) -> dict:
    try:
        result = extract_sources(text)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    except RuntimeError as e:
        raise HTTPException(status_code=502, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e)) from e

    rows = result["rows"]
    proj = current_project()
    base = resolve_output_base(chapter_title, fallback_stem)

    # אם כבר קיים קובץ לפרק (גם אם רווחים≠קווים תחתונים) —
    # שמור בשם הזהה לקובץ הקיים, כדי שטעינה מקושרת תמצא אותו.
    related = find_related(base)
    for key in ("excel", "word", "pdf"):
        existing = related.get(key)
        if existing:
            base = Path(existing).stem
            break

    if proj:
        excel_dir = Path(proj["folders"]["excel"])
        excel_dir.mkdir(parents=True, exist_ok=True)
        excel_path = excel_dir / f"{base}.xlsx"
    else:
        excel_dir = default_save_dir()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        excel_path = excel_dir / f"{base}_מקורות_{stamp}.xlsx"

    if rows:
        write_sources_xlsx(rows, excel_path)
        try:
            quotes = load_quotes(excel_path)
        except Exception:
            quotes = []
        session.quotes_path = excel_path
        session.quotes = quotes
        summary = _quotes_summary(quotes)
    else:
        summary = {
            "quote_count": 0,
            "ready_count": 0,
            "invalid_count": 0,
            "quotes": [],
        }

    return {
        "success": True,
        "count": result["count"],
        "cost_usd": result["cost_usd"],
        "input_tokens": result["input_tokens"],
        "output_tokens": result["output_tokens"],
        "truncated": result.get("truncated", False),
        "chunks": result.get("chunks", 1),
        "saved_in_project": bool(proj),
        "excel_name": excel_path.name if rows else "",
        "excel_path": str(excel_path) if rows else "",
        "quotes_name": excel_path.name if rows else "",
        **summary,
    }


@app.post("/api/sources/from-session")
def sources_from_session(req: SourcesExtractRequest):
    """הוצאת מקורות מקובץ ה-Word הפתוח בסשן ל-Excel."""
    _require_docx()
    text = _session_docx_text()
    if not text.strip():
        raise HTTPException(status_code=400, detail="המסמך ריק — אין טקסט להפקת מקורות")
    fallback = Path(session.docx_path.name).stem if session.docx_path else "מקורות"
    return _run_source_extraction(text, req.chapter_title, fallback)


@app.post("/api/sources/from-word")
async def sources_from_word(
    docx: UploadFile = File(...),
    chapter_title: str | None = Form(None),
):
    """הוצאת מקורות מקובץ Word שהועלה (בלי לטעון אותו למסך העריכה)."""
    session_dir = _session_dir()
    filename = docx.filename or "document.docx"
    tmp_path = session_dir / f"_sources_src_{filename}"
    with open(tmp_path, "wb") as f:
        shutil.copyfileobj(docx.file, f)

    try:
        handler = DocxHandler(tmp_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Word: {e}") from e

    text = "\n".join(p.text for p in handler.get_paragraphs() if p.text.strip())
    if not text.strip():
        raise HTTPException(status_code=400, detail="המסמך ריק — אין טקסט להפקת מקורות")
    return _run_source_extraction(text, chapter_title, Path(filename).stem)


@app.get("/api/sources/download")
def sources_download():
    if not session.quotes_path or not Path(session.quotes_path).exists():
        raise HTTPException(status_code=404, detail="אין קובץ מקורות זמין להורדה")
    path = Path(session.quotes_path)
    return FileResponse(
        path=str(path),
        filename=path.name,
        media_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )


@app.get("/api/tts/status")
def tts_status():
    ok = tts_configured()
    return {
        "configured": ok,
        "model": tts_model() if ok else None,
        "voice": tts_voice() if ok else None,
        "message": (
            None
            if ok
            else "חסר OPENAI_API_KEY ב־.env — צרי מפתח ב־platform.openai.com"
        ),
    }


@app.post("/api/tts")
def tts_speak(req: TtsSpeakRequest):
    if not tts_configured():
        raise HTTPException(
            status_code=503,
            detail="חסר OPENAI_API_KEY ב־.env — צרי מפתח ב־platform.openai.com",
        )
    try:
        audio = synthesize_mp3(req.text)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e)) from e
    except Exception as e:
        raise HTTPException(
            status_code=502, detail=f"שגיאת OpenAI TTS: {e}"
        ) from e
    return Response(content=audio, media_type="audio/mpeg")


@app.get("/")
def index():
    return FileResponse(FRONTEND_DIR / "index.html")


@app.get("/compare")
def compare_page():
    return RedirectResponse(url="/", status_code=302)


app.mount("/static", StaticFiles(directory=str(FRONTEND_DIR)), name="static")

_ASSETS_DIR = ROOT / "assest"
if _ASSETS_DIR.is_dir():
    app.mount("/assets", StaticFiles(directory=str(_ASSETS_DIR)), name="assets")
