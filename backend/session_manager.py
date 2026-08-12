"""ניהול סשנים מרובים במקביל — כל טאב דפדפן עם מזהה נפרד.

המצב נשמר גם לדיסק, כדי שריענון שרת (--reload) לא יאבד Word/Excel שכבר נטענו.
"""
from __future__ import annotations

import json
import re
import threading
import uuid
from contextvars import ContextVar
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from backend.docx_handler import DocxHandler
from backend.quotes_loader import Quote, load_quotes

# UUID מלא, או מזהה פשוט מהדפדפן (למקרה שאין crypto.randomUUID)
SESSION_ID_RE = re.compile(r"^[0-9a-zA-Z_-]{8,80}$")
SESSION_HEADER = "X-Session-Id"
STATE_FILE = "session_state.json"

_current: ContextVar["SessionState | None"] = ContextVar("current_session", default=None)
_lock = threading.Lock()


@dataclass
class SessionState:
    session_id: str
    docx_path: Path | None = None
    quotes_path: Path | None = None
    pdf_path: Path | None = None
    docx_handler: DocxHandler | None = None
    quotes: list[Quote] = field(default_factory=list)
    last_used: datetime = field(default_factory=lambda: datetime.now(timezone.utc))
    _store: "SessionStore | None" = field(default=None, repr=False, compare=False)

    def touch(self) -> None:
        self.last_used = datetime.now(timezone.utc)

    def reset(self) -> None:
        self.docx_path = None
        self.quotes_path = None
        self.pdf_path = None
        self.docx_handler = None
        self.quotes = []
        self.persist()

    def persist(self) -> None:
        if self._store is None:
            return
        self._store.save_state(self)


class SessionStore:
    def __init__(self, root: Path) -> None:
        self.root = Path(root)
        self.root.mkdir(parents=True, exist_ok=True)
        self._sessions: dict[str, SessionState] = {}

    def dir_for(self, session_id: str) -> Path:
        path = self.root / session_id
        path.mkdir(parents=True, exist_ok=True)
        return path

    def _state_path(self, session_id: str) -> Path:
        return self.dir_for(session_id) / STATE_FILE

    def save_state(self, state: SessionState) -> None:
        payload = {
            "session_id": state.session_id,
            "docx_path": state.docx_path.name if state.docx_path else None,
            "quotes_path": state.quotes_path.name if state.quotes_path else None,
            "pdf_path": state.pdf_path.name if state.pdf_path else None,
            "last_used": state.last_used.isoformat(),
        }
        path = self._state_path(state.session_id)
        try:
            path.write_text(
                json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except OSError:
            pass

    def _restore_into(self, state: SessionState) -> None:
        """טוען נתיבים ו־handlers מדיסק אם הסשן בזיכרון ריק אחרי reload."""
        path = self._state_path(state.session_id)
        if not path.exists():
            return
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return

        session_dir = self.dir_for(state.session_id)

        docx_name = data.get("docx_path")
        if docx_name and not state.docx_handler:
            docx_path = session_dir / docx_name
            if docx_path.exists():
                try:
                    state.docx_path = docx_path
                    state.docx_handler = DocxHandler(docx_path)
                except Exception:
                    state.docx_path = None
                    state.docx_handler = None

        quotes_name = data.get("quotes_path")
        if quotes_name and not state.quotes:
            quotes_path = session_dir / quotes_name
            if quotes_path.exists():
                try:
                    state.quotes_path = quotes_path
                    state.quotes = load_quotes(quotes_path)
                except Exception:
                    state.quotes_path = None
                    state.quotes = []

        pdf_name = data.get("pdf_path")
        if pdf_name and not state.pdf_path:
            pdf_path = session_dir / pdf_name
            if pdf_path.exists():
                state.pdf_path = pdf_path

    def get_or_create(self, session_id: str | None) -> SessionState:
        if session_id and SESSION_ID_RE.match(session_id):
            sid = session_id
        else:
            sid = str(uuid.uuid4())
        with _lock:
            state = self._sessions.get(sid)
            created = state is None
            if created:
                state = SessionState(session_id=sid, _store=self)
                self._sessions[sid] = state
                self.dir_for(sid)
                self._restore_into(state)
            else:
                # אחרי reload ייתכן שיש state בזיכרון בלי handler — נסה שחזור
                if state.docx_handler is None or (
                    not state.quotes and state.quotes_path is None
                ):
                    state._store = self
                    self._restore_into(state)
            state._store = self
            state.touch()
            return state

    def count(self) -> int:
        with _lock:
            return len(self._sessions)


class SessionProxy:
    """מאפשר להשאיר קריאות session.xxx בקוד הקיים, עם סשן לפי בקשה."""

    def __getattr__(self, name: str):
        state = _current.get()
        if state is None:
            raise RuntimeError("אין סשן פעיל לבקשה זו")
        return getattr(state, name)

    def __setattr__(self, name: str, value) -> None:
        state = _current.get()
        if state is None:
            raise RuntimeError("אין סשן פעיל לבקשה זו")
        setattr(state, name, value)
        # שמירה אוטומטית כשמשנים נתיבים/handler
        if name in ("docx_path", "quotes_path", "pdf_path", "docx_handler", "quotes"):
            try:
                state.persist()
            except Exception:
                pass


def set_current_session(state: SessionState):
    return _current.set(state)


def reset_current_session(token) -> None:
    _current.reset(token)


def get_current_session() -> SessionState | None:
    return _current.get()


def parse_session_id(raw: str | None) -> str | None:
    if not raw:
        return None
    value = raw.strip()
    if SESSION_ID_RE.match(value):
        return value
    return None
