"""הפקת מקורות תורניים מטקסט עברי באמצעות Claude, וכתיבתם ל־Excel.

מודול משותף: משמש גם את נקודות הקצה בשרת וגם את הסקריפט העצמאי citation.py.
המפתח והמודל נטענים מ־.env דרך backend.ocr_settings (OCR_API_KEY / ANTHROPIC_API_KEY).
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from backend.ocr_settings import cost_from_tokens, ensure_anthropic_env, ocr_model

SYSTEM_INSTRUCTIONS = """
You are an expert digital Torah scholar and biblical researcher, deeply proficient in Biblical texts, Rabbinic literature (Mishnah, Tosefta, Talmud Bavli and Yerushalmi), Midrashim, and classical commentaries. Your task is to receive a Hebrew text, identify all biblical and rabbinic quotes or distinct references within it, cross-reference them with reliable online databases (e.g., Sefaria), and generate a structured JSON output.

You MUST respond ONLY with a valid JSON array of objects. Do not include markdown code blocks (like ```json), commentary, or emojis.

Each JSON object in the array must contain exactly these 4 keys:
1. "original_quote": The exact quote as it appeared in the user's input text.
2. "source_location": Standardized citation format in Hebrew (e.g., שמות כ"א י"ז, ברכות ה ע"א).
3. "vocalized_text": Official fully vocalized (מנוקד) source text, completely clean of cantillation marks (טעמי מקרא).
4. "url_link": Direct valid URL link to the page on Sefaria.

Strict Rules:
- No emojis or visual icons under any circumstances.
- Exact wording word-for-word for vocalized text.
- Clean vocalized text from Ta'amrei Mikra.
- If no sources are found, return an empty JSON array: []
""".strip()

# עמודות תואמות ל־backend/quotes_loader (כדי שהקובץ ייטען חזרה בלי ניחוש)
XLSX_HEADERS = ["טקסט_במסמך", "טקסט_מנוקד", "מקור", "קישור"]

# הגנה מפני קלט ענק / עלות מופרזת בקריאה אחת
MAX_INPUT_CHARS = 60000

# תקרת פלט — Claude 3.5 Sonnet תומך עד 8192 טוקנים
MAX_OUTPUT_TOKENS = 8000


def extract_json_array(text: str) -> list[dict[str, Any]]:
    """מחלץ מערך JSON מתשובת המודל, גם אם עטוף בטקסט/```."""
    cleaned = (text or "").strip()
    if cleaned.startswith("```"):
        cleaned = cleaned.split("\n", 1)[-1] if "\n" in cleaned else cleaned
        if cleaned.endswith("```"):
            cleaned = cleaned[:-3]
    start = cleaned.find("[")
    end = cleaned.rfind("]")
    if start != -1 and end != -1 and end > start:
        cleaned = cleaned[start : end + 1]
    data = json.loads(cleaned)
    if not isinstance(data, list):
        raise ValueError("התשובה אינה מערך JSON")
    return data


def _normalize_rows(data: list[dict[str, Any]]) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for item in data:
        if not isinstance(item, dict):
            continue
        plain = str(item.get("original_quote", "") or "").strip()
        vocalized = str(item.get("vocalized_text", "") or "").strip()
        source = str(item.get("source_location", "") or "").strip()
        url = str(item.get("url_link", "") or "").strip()
        if not plain and not vocalized:
            continue
        rows.append(
            {"plain": plain, "vocalized": vocalized, "source": source, "url": url}
        )
    return rows


def extract_sources(text: str) -> dict[str, Any]:
    """מפיק מקורות מטקסט. מחזיר rows מנורמלים + אומדן עלות בפועל."""
    text = (text or "").strip()
    if not text:
        raise ValueError("אין טקסט להפקת מקורות")
    if len(text) > MAX_INPUT_CHARS:
        raise ValueError(
            f"הטקסט ארוך מדי ({len(text):,} תווים). "
            f"מומלץ לפצל לפרקים (מקסימום {MAX_INPUT_CHARS:,} תווים לקריאה)."
        )

    ensure_anthropic_env()
    import anthropic

    client = anthropic.Anthropic()
    message = client.messages.create(
        model=ocr_model(),
        max_tokens=MAX_OUTPUT_TOKENS,
        thinking={"type": "disabled"},
        system=SYSTEM_INSTRUCTIONS,
        messages=[{"role": "user", "content": text}],
    )

    if not message.content:
        raise RuntimeError("לא התקבלה תשובה מהמודל.")
    raw = "".join(getattr(block, "text", "") for block in message.content).strip()
    if not raw:
        raise RuntimeError("התשובה מהמודל ריקה.")

    try:
        data = extract_json_array(raw)
    except (json.JSONDecodeError, ValueError) as e:
        preview = raw[:400]
        raise RuntimeError(
            f"התשובה מהמודל אינה JSON תקין: {e}\n\nתחילת התשובה:\n{preview}"
        ) from e

    rows = _normalize_rows(data)

    usage = getattr(message, "usage", None)
    input_tokens = int(getattr(usage, "input_tokens", 0) or 0)
    output_tokens = int(getattr(usage, "output_tokens", 0) or 0)

    return {
        "rows": rows,
        "count": len(rows),
        "input_tokens": input_tokens,
        "output_tokens": output_tokens,
        "cost_usd": round(cost_from_tokens(input_tokens, output_tokens), 4),
        "truncated": getattr(message, "stop_reason", None) == "max_tokens",
    }


def write_sources_xlsx(rows: list[dict[str, str]], path: Path) -> Path:
    """כותב את המקורות ל־Excel מעוצב עם כותרות תקניות (RTL)."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "טבלת מקורות"
    ws.sheet_view.showGridLines = True
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    for col_num, header in enumerate(XLSX_HEADERS, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="365F91", end_color="365F91", fill_type="solid"
        )
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    for row_idx, item in enumerate(rows, 2):
        url = (item.get("url") or "").strip()
        ws.cell(row=row_idx, column=1, value=item.get("plain", ""))
        ws.cell(row=row_idx, column=2, value=item.get("vocalized", ""))
        ws.cell(row=row_idx, column=3, value=item.get("source", ""))

        link_cell = ws.cell(row=row_idx, column=4)
        if url:
            link_cell.value = "קישור למקור"
            link_cell.hyperlink = url
            link_cell.font = Font(
                name="Arial", size=10, color="0000FF", underline="single"
            )

        fill_color = "F2F5F8" if row_idx % 2 == 0 else "FFFFFF"
        row_fill = PatternFill(
            start_color=fill_color, end_color=fill_color, fill_type="solid"
        )
        for col_idx in range(1, 5):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            cell.fill = row_fill
            if col_idx in (1, 2):
                cell.alignment = Alignment(
                    horizontal="right", vertical="top", wrap_text=True
                )
                cell.font = Font(name="Arial", size=10)
            elif col_idx == 3:
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
                cell.font = Font(name="Arial", size=10, bold=True)
            elif col_idx == 4:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = {1: 45, 2: 55, 3: 25, 4: 18}
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "A2"
    wb.save(str(path))
    return path
