from __future__ import annotations

import shutil
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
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
        self.docx_handler: DocxHandler | None = None
        self.quotes: list[Quote] = []

    def reset(self) -> None:
        self.docx_path = None
        self.quotes_path = None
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


def _get_quote(quote_id: int) -> Quote:
    for q in session.quotes:
        if q.id == quote_id:
            return q
    raise HTTPException(status_code=404, detail="ציטוט לא נמצא")


def _require_session() -> None:
    if not session.docx_handler:
        raise HTTPException(status_code=400, detail="יש לטעון קבצים תחילה")


@app.post("/api/load")
async def load_files(
    docx: UploadFile = File(...),
    quotes_file: UploadFile = File(...),
):
    session_dir = DATA_DIR / "session"
    if session_dir.exists():
        shutil.rmtree(session_dir)
    session_dir.mkdir(parents=True)

    docx_path = session_dir / (docx.filename or "document.docx")
    quotes_filename = quotes_file.filename or "quotes.xlsx"
    quotes_path = session_dir / quotes_filename

    with open(docx_path, "wb") as f:
        shutil.copyfileobj(docx.file, f)
    with open(quotes_path, "wb") as f:
        shutil.copyfileobj(quotes_file.file, f)

    try:
        quotes = load_quotes(quotes_path)
        handler = DocxHandler(docx_path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e)) from e

    session.docx_path = docx_path
    session.quotes_path = quotes_path
    session.docx_handler = handler
    session.quotes = quotes

    paragraphs = handler.get_paragraphs()
    ready_count = sum(1 for q in quotes if not q.replace_error)
    invalid_count = len(quotes) - ready_count

    return {
        "success": True,
        "docx_name": docx_path.name,
        "quotes_name": quotes_path.name,
        "quote_count": len(quotes),
        "ready_count": ready_count,
        "invalid_count": invalid_count,
        "paragraph_count": len(paragraphs),
        "paragraphs": [{"index": p.index, "text": p.text, "source": p.source} for p in paragraphs],
        "quotes": [q.to_dict() for q in quotes],
    }


@app.get("/api/document")
def get_document():
    _require_session()
    assert session.docx_handler
    paragraphs = session.docx_handler.get_paragraphs()
    return {
        "paragraphs": [{"index": p.index, "text": p.text, "source": p.source} for p in paragraphs],
    }


@app.get("/api/quotes")
def get_quotes():
    _require_session()
    return {"quotes": [q.to_dict() for q in session.quotes]}


@app.post("/api/locate")
def locate_quote(req: LocateRequest):
    _require_session()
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
    _require_session()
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
    _require_session()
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
    _require_session()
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
    _require_session()
    assert session.docx_handler
    return {
        "dirty": session.docx_handler.dirty,
        "docx_name": session.docx_path.name if session.docx_path else "",
    }


@app.get("/")
def index():
    return FileResponse(FRONTEND_DIR / "index.html")


app.mount("/static", StaticFiles(directory=str(FRONTEND_DIR)), name="static")
