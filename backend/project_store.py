"""ניהול פרויקט ספר: תיקיות, שמות פרקים, נתיב אחרון."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from backend.ocr_settings import ROOT, default_save_dir

FOLDER_SOURCE = "ספר מקור"
FOLDER_PDF = "פרקי הספר לפענוח – PDF"
FOLDER_WORD = "קבצי וורד"
FOLDER_EXCEL = "קבצי אקסל – מקורות"

FOLDER_KEYS = {
    "source": FOLDER_SOURCE,
    "pdf": FOLDER_PDF,
    "word": FOLDER_WORD,
    "excel": FOLDER_EXCEL,
}

STATE_PATH = ROOT / "data" / "project_state.json"


def sanitize_base_name(title: str | None, fallback_number: int | None = None) -> str:
    """שם קובץ חוקי: כותרת פרק מנוקה, או מספר."""
    raw = (title or "").strip()
    if raw:
        cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", raw)
        cleaned = re.sub(r"\s+", "_", cleaned).strip("._ ")
        cleaned = cleaned[:80]
        if cleaned:
            return cleaned
    n = fallback_number if fallback_number is not None else 1
    return f"{int(n):02d}"


def normalize_base_key(name: str) -> str:
    """מפתח השוואה: רווחים וקווים תחתונים נחשבים זהים."""
    s = (name or "").strip().lower()
    s = Path(s).stem
    s = re.sub(r"[\s_]+", "_", s)
    return s.strip("._ ")


def suggested_root() -> Path:
    return default_save_dir()


def load_state() -> dict[str, Any]:
    if not STATE_PATH.exists():
        return {"last_project_root": "", "book_name": ""}
    try:
        return json.loads(STATE_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {"last_project_root": "", "book_name": ""}


def save_state(state: dict[str, Any]) -> None:
    STATE_PATH.parent.mkdir(parents=True, exist_ok=True)
    STATE_PATH.write_text(
        json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def get_last_project_root() -> Path | None:
    raw = (load_state().get("last_project_root") or "").strip()
    if not raw:
        return None
    path = Path(raw)
    return path if path.is_dir() else None


def project_paths(root: Path) -> dict[str, Path]:
    return {key: root / name for key, name in FOLDER_KEYS.items()}


def ensure_project_folders(root: Path) -> dict[str, Path]:
    root.mkdir(parents=True, exist_ok=True)
    paths = project_paths(root)
    for p in paths.values():
        p.mkdir(parents=True, exist_ok=True)
    return paths


def looks_like_project(root: Path) -> bool:
    """פרויקט תקין אם קיימות לפחות שתיים מארבע התיקיות, או כולן."""
    if not root.is_dir():
        return False
    # תיקיית השורש המוצע עצמה אינה פרויקט — פרויקט הוא תמיד תיקייה בתוכה
    try:
        if root.resolve() == suggested_root().expanduser().resolve():
            return False
    except Exception:
        pass
    found = sum(1 for name in FOLDER_KEYS.values() if (root / name).is_dir())
    return found >= 2


def resolve_project_root(path: Path) -> Path:
    """
    מנרמל נתיב שנבחר: אם זו אחת מארבע התת־תיקיות / קובץ בתוכן —
    עולים לשורש הפרויקט.
    """
    path = path.expanduser().resolve()
    candidates: list[Path] = []
    if path.is_file():
        candidates.extend([path.parent, path.parent.parent])
    else:
        candidates.append(path)
        candidates.append(path.parent)

    folder_names = set(FOLDER_KEYS.values())
    for cand in candidates:
        if not cand or not cand.exists():
            continue
        if cand.name in folder_names and looks_like_project(cand.parent):
            return cand.parent
        if looks_like_project(cand):
            return cand
    return path if path.is_dir() else path.parent


def list_projects_under_suggested() -> list[dict[str, Any]]:
    root = suggested_root()
    root.mkdir(parents=True, exist_ok=True)
    reserved = set(FOLDER_KEYS.values())
    items: list[dict[str, Any]] = []
    for child in sorted(root.iterdir(), key=lambda p: p.name.lower()):
        if not child.is_dir():
            continue
        # תיקיות הפנים של פרויקט אינן פרויקטים בפני עצמן
        if child.name in reserved:
            continue
        items.append(
            {
                "name": child.name,
                "path": str(child),
                "is_project": looks_like_project(child),
            }
        )
    return items


def open_project(
    root: Path, book_name: str = "", resolve: bool = True
) -> dict[str, Any]:
    root = root.expanduser().resolve()
    if resolve:
        root = resolve_project_root(root)
    # אף פעם לא הופכים את תיקיית השורש המוצע עצמה לפרויקט
    if root == suggested_root().expanduser().resolve():
        raise ValueError(
            "זו תיקיית השורש — בחרי או צרי תיקיית פרויקט בתוכה (למשל בשם הספר)"
        )
    paths = ensure_project_folders(root)
    state = load_state()
    state["last_project_root"] = str(root)
    if book_name:
        state["book_name"] = book_name
    elif not state.get("book_name"):
        state["book_name"] = root.name
    save_state(state)
    return public_project(root, paths, state.get("book_name", ""))


def open_or_create_under_suggested(book_name: str) -> dict[str, Any]:
    safe = sanitize_base_name(book_name, 1)
    root = suggested_root() / safe
    # פרויקט חדש נוצר תמיד כתיקייה בשם שנבחר, בלי לטפס לשורש המוצע —
    # כדי שארבע התיקיות ייווצרו תחתיו ולא ישירות תחת "חידוש ספרות קודש"
    return open_project(root, book_name=safe, resolve=False)


def public_project(
    root: Path, paths: dict[str, Path] | None = None, book_name: str = ""
) -> dict[str, Any]:
    paths = paths or project_paths(root)
    return {
        "project_root": str(root),
        "book_name": book_name or root.name,
        "folders": {k: str(v) for k, v in paths.items()},
        "folder_labels": dict(FOLDER_KEYS),
        "suggested_root": str(suggested_root()),
    }


def current_project() -> dict[str, Any] | None:
    root = get_last_project_root()
    if not root:
        return None
    state = load_state()
    # לא יוצרים תיקיות בקריאת סטטוס — רק מדווחים על הפרויקט הקיים,
    # כדי לא ליצור מחדש תיקיות בשורש המוצע
    paths = project_paths(root)
    return public_project(root, paths, state.get("book_name", ""))


def list_chapter_pdfs(root: Path | None = None) -> list[dict[str, str]]:
    root = root or get_last_project_root()
    if not root:
        return []
    pdf_dir = project_paths(root)["pdf"]
    if not pdf_dir.is_dir():
        return []
    items = []
    for p in sorted(pdf_dir.glob("*.pdf")):
        items.append({"base": p.stem, "name": p.name, "path": str(p)})
    return items


def find_related(base: str, root: Path | None = None) -> dict[str, Any]:
    """מאתר PDF/Word/Excel עם אותו בסיס־שם בתיקיות הפרויקט."""
    root = root or get_last_project_root()
    if not root:
        return {"base": base, "pdf": None, "word": None, "excel": None}
    paths = project_paths(root)
    base = Path(base).stem
    wanted = normalize_base_key(base)

    def pick(folder: Path, exts: tuple[str, ...]) -> str | None:
        if not folder.is_dir():
            return None
        # התאמה מדויקת קודם
        for ext in exts:
            candidate = folder / f"{base}{ext}"
            if candidate.is_file():
                return str(candidate)
        # ואז התאמה מנורמלת (רווח ↔ קו תחתון, וכו')
        for f in folder.iterdir():
            if (
                f.is_file()
                and f.suffix.lower() in exts
                and normalize_base_key(f.stem) == wanted
            ):
                return str(f)
        return None

    return {
        "base": base,
        "pdf": pick(paths["pdf"], (".pdf",)),
        "word": pick(paths["word"], (".docx",)),
        "excel": pick(paths["excel"], (".xlsx", ".xls", ".csv")),
        "folders": {k: str(v) for k, v in paths.items()},
    }


def next_numeric_base(root: Path | None = None) -> str:
    root = root or get_last_project_root()
    if not root:
        return "01"
    used = set()
    for key in ("pdf", "word", "excel"):
        folder = project_paths(root)[key]
        if not folder.is_dir():
            continue
        for f in folder.iterdir():
            if f.is_file() and re.fullmatch(r"\d{1,3}", f.stem):
                used.add(int(f.stem))
    n = 1
    while n in used:
        n += 1
    return f"{n:02d}"


def resolve_output_base(chapter_title: str | None, pdf_stem: str | None) -> str:
    if chapter_title and chapter_title.strip():
        return sanitize_base_name(chapter_title)
    if pdf_stem and pdf_stem.strip():
        return sanitize_base_name(pdf_stem)
    return next_numeric_base()
