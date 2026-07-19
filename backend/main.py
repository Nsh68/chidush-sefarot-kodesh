from __future__ import annotations

import shutil
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from backend.docx_handler import DocxHandler
from backend.quotes_loader import Quote, load_quotes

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
)


class SessionState:
    def __init__(self) -> None:
        self.docx_path: Path | None = None
        self.quotes_path: Path | None = None
        self.pdf_path: Path | None = None
        self.docx_handler: DocxHandler | None = None
        self.quotes: list[Quote] = []

    def reset(self) -> None:
        self.docx_path = None
        self.quotes_path = None
        self.pdf_path = None
        self.docx_handler = None
        self.quotes = []


session = SessionState()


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


def _session_dir() -> Path:
    path = DATA_DIR / "session"
    path.mkdir(parents=True, exist_ok=True)
    return path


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
    )
    if result.get("success"):
        quote.status = "הוחלף"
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
        "has_docx": bool(session.docx_handler),
        "has_quotes": bool(session.quotes),
        "dirty": bool(session.docx_handler and session.docx_handler.dirty),
        "docx_name": session.docx_path.name if session.docx_path else "",
        "quotes_name": session.quotes_path.name if session.quotes_path else "",
        "has_pdf": bool(session.pdf_path and session.pdf_path.exists()),
        "pdf_name": session.pdf_path.name if session.pdf_path else "",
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


@app.get("/")
def index():
    return FileResponse(FRONTEND_DIR / "index.html")


@app.get("/compare")
def compare_page():
    return RedirectResponse(url="/", status_code=302)


app.mount("/static", StaticFiles(directory=str(FRONTEND_DIR)), name="static")
