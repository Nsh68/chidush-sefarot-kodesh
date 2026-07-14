from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from pathlib import Path

import re

from openpyxl import load_workbook

from backend.quote_fields import (
    looks_like_source,
    looks_like_vocalized,
    pick_verse_and_ref,
    split_embedded_ref,
    validate_quote_for_replace,
)

HEBREW_RE = re.compile(r"[\u0590-\u05FF]")

COLUMN_ALIASES = {
    "טקסט_במסמך": [
        "טקסט_במסמך", "טקסט במסמך", "טקסט לא מנוקד", "text_in_doc", "plain",
    ],
    "טקסט_מנוקד": [
        "טקסט_מנוקד", "טקסט מנוקד", "מנוקד", "vocalized", "niqqud",
    ],
    "מקור": [
        "מקור", "מקורות", "הפניה", "מקור_הפניה", "מקור הפניה",
        "source", "ref", "reference",
    ],
    "סטטוס": ["סטטוס", "status"],
}

SUPPORTED_QUOTE_EXTENSIONS = {".xlsx", ".xls", ".csv"}


@dataclass
class Quote:
    id: int
    plain_text: str
    vocalized_text: str
    source: str
    status: str = "ממתין"
    replace_error: str = ""

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "plain_text": self.plain_text,
            "vocalized_text": self.vocalized_text,
            "source": self.source,
            "status": self.status,
            "replace_error": self.replace_error,
            "can_replace": not self.replace_error and self.status not in ("הוחלף", "דולג"),
        }


def _guess_vocal_source_cols(rows: list[list], col_a: int, col_b: int) -> tuple[int, int]:
    """מחזיר (עמודת_מנוקד, עמודת_מקור) מתוך שתי עמודות."""
    score_a_vocal = score_b_vocal = 0
    score_a_source = score_b_source = 0
    for row in rows[:12]:
        if col_a < len(row):
            a = _cell_value(row[col_a])
            if looks_like_vocalized(a):
                score_a_vocal += 1
            if looks_like_source(a):
                score_a_source += 1
        if col_b < len(row):
            b = _cell_value(row[col_b])
            if looks_like_vocalized(b):
                score_b_vocal += 1
            if looks_like_source(b):
                score_b_source += 1
    if score_b_vocal > score_a_vocal and score_a_source >= score_b_source:
        return col_b, col_a
    if score_a_vocal > score_b_vocal and score_b_source > score_a_source:
        return col_a, col_b
    return col_a, col_b


def _cell_value(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    while len(text) >= 2 and text[0] in '"\'""' and text[-1] in '"\'""':
        text = text[1:-1].strip()
    return text


def _normalize_header(header: str) -> str:
    return header.replace("\ufeff", "").strip().lower().replace(" ", "_")


def _resolve_column(headers: list[str], key: str) -> int | None:
    normalized = [_normalize_header(h) for h in headers]
    for alias in COLUMN_ALIASES[key]:
        norm_alias = _normalize_header(alias)
        if norm_alias in normalized:
            return normalized.index(norm_alias)
    return None


def _quotes_from_rows(rows: list[list]) -> list[Quote]:
    if not rows:
        return []

    headers = [_cell_value(c) for c in rows[0]]
    col_plain = _resolve_column(headers, "טקסט_במסמך")
    col_vocal = _resolve_column(headers, "טקסט_מנוקד")
    col_source = _resolve_column(headers, "מקור")
    col_status = _resolve_column(headers, "סטטוס")
    data_rows = rows[1:]

    if col_plain is None or col_vocal is None:
        known = {
            _normalize_header(a)
            for aliases in COLUMN_ALIASES.values()
            for a in aliases
        }
        has_known_header = any(_normalize_header(h) in known for h in headers)
        if len(headers) >= 2 and not has_known_header:
            col_plain = 0
            if len(headers) >= 3:
                col_vocal, col_source = _guess_vocal_source_cols(data_rows, 1, 2)
            else:
                col_vocal, col_source = 1, None
            data_rows = rows
        else:
            found = ", ".join(headers) if headers else "(ריק)"
            raise ValueError(
                f'קובץ הציטוטים חייב לכלול עמודות "טקסט_במסמך" ו-"טקסט_מנוקד". '
                f"נמצאו עמודות: {found}"
            )

    quotes: list[Quote] = []
    for quote_id, row in enumerate(data_rows):
        if not row:
            continue
        plain = _cell_value(row[col_plain]) if col_plain < len(row) else ""
        vocal = _cell_value(row[col_vocal]) if col_vocal < len(row) else ""
        if not plain and not vocal:
            continue
        # דילוג על שורת כותרת/הסבר בטבלה (לא ציטוט אמיתי)
        if (
            plain.startswith("א.")
            and "ציטוט" in plain
            and ("מקורי" in plain or "מסמך" in plain)
        ):
            continue
        source = ""
        if col_source is not None and col_source < len(row):
            source = _cell_value(row[col_source])
        vocal, source = split_embedded_ref(vocal, source)
        verse, ref = pick_verse_and_ref(vocal, source)
        if verse:
            vocal = verse
        if ref:
            source = ref
        status = "ממתין"
        if col_status is not None and col_status < len(row):
            status = _cell_value(row[col_status]) or "ממתין"
        replace_error = validate_quote_for_replace(plain, vocal, source) or ""
        quotes.append(
            Quote(
                id=quote_id,
                plain_text=plain,
                vocalized_text=vocal,
                source=source,
                status=status,
                replace_error=replace_error,
            )
        )
    return quotes


def _load_xlsx_rows(path: Path) -> list[list]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    wb.close()
    while rows and not any(_cell_value(c) for c in rows[0]):
        rows.pop(0)
    return rows


def _detect_csv_delimiter(first_line: str) -> str:
    if first_line.count(";") > first_line.count(","):
        return ";"
    if "\t" in first_line and first_line.count("\t") > first_line.count(","):
        return "\t"
    return ","


def _text_quality(text: str) -> tuple[int, int, int]:
    hebrew = len(HEBREW_RE.findall(text))
    qmarks = text.count("?")
    first = text.splitlines()[0] if text else ""
    header_q = first.count("?")
    return hebrew, qmarks, header_q


def _validate_readable_hebrew(text: str, *, file_kind: str = "CSV") -> None:
    hebrew, qmarks, header_q = _text_quality(text)
    if hebrew >= 5:
        return
    if qmarks >= 20 or header_q >= 3:
        raise ValueError(
            f"קובץ ה-{file_kind} פגום — העברית הוחלפה בסימני שאלה (?). "
            "זה קורה כששומרים CSV בקידוד שגוי. "
            "פתרון מומלץ: טעני את קובץ ה-Excel המקורי (.xlsx) במקום CSV. "
            'אם אין Excel — ב-Excel: קובץ → שמור בשם → '
            '"CSV UTF-8 (מופרד בפסיקים) (*.csv)"'
        )
    if hebrew == 0 and len(text.strip()) > 50:
        raise ValueError(
            f"קובץ ה-{file_kind} לא מכיל טקסט עברי. "
            "בדקי שזה הקובץ הנכון, או טעני קובץ Excel (.xlsx)."
        )


def _decode_csv_bytes(raw: bytes) -> str:
    """בוחר קידוד — כולל UTF-16 ו-Windows Hebrew."""
    if raw.startswith(b"\xff\xfe"):
        text = raw[2:].decode("utf-16-le")
        _validate_readable_hebrew(text)
        return text
    if raw.startswith(b"\xfe\xff"):
        text = raw[2:].decode("utf-16-be")
        _validate_readable_hebrew(text)
        return text

    candidates: list[tuple[int, str]] = []
    for encoding in (
        "utf-8-sig", "utf-8", "cp1255", "windows-1255",
        "iso-8859-8", "iso-8859-8-i", "cp1252", "latin-1",
    ):
        try:
            text = raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
        hebrew, qmarks, header_q = _text_quality(text)
        if header_q > 3 and hebrew < 3:
            continue
        if hebrew < 3 and qmarks > hebrew * 5 + 10:
            continue
        score = hebrew * 30 - qmarks * 10 - header_q * 20
        candidates.append((score, text))

    if not candidates:
        raise ValueError(
            "קובץ CSV לא קריא — העברית אבדה או הקידוד לא נתמך. "
            "טעני קובץ Excel (.xlsx) במקום."
        )

    candidates.sort(key=lambda x: x[0], reverse=True)
    best_score, best_text = candidates[0]
    if best_score < 10:
        _validate_readable_hebrew(best_text)
    return best_text


def _load_csv_rows(path: Path) -> list[list]:
    raw = path.read_bytes()
    text = _decode_csv_bytes(raw)

    first_line = text.splitlines()[0] if text else ""
    delimiter = _detect_csv_delimiter(first_line)
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    return [row for row in reader if any(cell.strip() for cell in row)]


def _validate_quote_rows(rows: list[list], file_kind: str) -> None:
    if not rows:
        return
    sample_cells = []
    for row in rows[:8]:
        for cell in row[:4]:
            val = _cell_value(cell)
            if val:
                sample_cells.append(val)
    if sample_cells:
        _validate_readable_hebrew("\n".join(sample_cells), file_kind=file_kind)


def load_quotes(path: Path) -> list[Quote]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        rows = _load_csv_rows(path)
        _validate_quote_rows(rows, "CSV")
    elif suffix in (".xlsx", ".xls"):
        rows = _load_xlsx_rows(path)
        _validate_quote_rows(rows, "Excel")
    else:
        raise ValueError(
            f"פורמט לא נתמך: {suffix}. נתמכים: Excel (.xlsx) ו-CSV (.csv)"
        )
    quotes = _quotes_from_rows(rows)
    if quotes:
        sample = "\n".join(
            q.plain_text + q.vocalized_text + q.source for q in quotes[:5]
        )
        _validate_readable_hebrew(sample, file_kind=suffix.lstrip(".").upper())
    return quotes
