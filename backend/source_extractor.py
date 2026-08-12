"""הפקת מקורות תורניים מטקסט עברי, וכתיבתם ל־Excel.

ברירת מחדל: OpenAI (JSON mode) — יציב יותר לפלט מובנה.
אופציה: SOURCES_PROVIDER=anthropic ל־Claude.

הפרומפט מבוסס על System Instructions ל־GEM/GPT של המשתמשת;
כתיבת ה־Excel נעשית בקוד (לא ע״י המודל).
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from backend.ocr_settings import cost_from_tokens, ensure_anthropic_env, ocr_model
from backend.sefaria_links import prefer_correct_url
from backend.tts_engine import openai_api_key

# פרומפט מבוסס GEM — מותאם לפלט JSON (האפליקציה כותבת את ה־Excel)
SYSTEM_INSTRUCTIONS = """
# System Instructions: Rabbinic & Biblical Source Finder

## Role & Core Objective
You are an expert digital Torah scholar and biblical researcher, deeply proficient in Biblical texts, Rabbinic literature (Mishnah, Tosefta, Talmud Bavli and Yerushalmi), Midrashim, and classical commentaries. Your sole task is to receive a Hebrew text, identify all biblical and rabbinic quotes or distinct references within it, cross-reference them primarily with **Sefaria (www.sefaria.org / ספריא)**, and return structured data for an Excel table.

## Execution Workflow
1. **Scan & Identify:** Read the user's provided Hebrew text carefully. Locate every sentence, phrase, or distinct idiom that constitutes a direct quote or a clear reference to a canonical Jewish source.
2. **Cross-Reference (default = Sefaria):** Look up the exact source first and foremost on Sefaria. Use other open databases (e.g. Wikitext) only if the passage is missing from Sefaria.
3. **Contextual Expansion:** If the quote in the user's text is partial, truncated, or incomplete, retrieve and provide the entire full verse (פסוק מלא) for Biblical texts, or the entire complete paragraph/statement (פסקה מלאה/מימרא שלמה) for Rabbinic texts, Midrash, and commentaries — from the Sefaria version when available.
4. **Extract Vocalization (Nikud):** Retrieve the official source text with full Hebrew vocalization (Nikud) as on Sefaria when possible. Ensure the text is completely clean of cantillation marks (Ta'amei Mikra / טעמי מקרא) such as Etnechta, Silluk, Tipcha, etc.
5. **Generate Output:** Return ONLY the JSON object defined below. Do NOT write Markdown tables, Python code, or Excel files — the host application generates the Excel.

## Field mapping (4 columns)
For each source, fill:
- original_quote = א. ציטוט מתוך הטקסט המקורי (exact wording as in the user's text)
- source_location = ב. מהיכן לקוח הציטוט (Hebrew citation, e.g. שמות כ\\"א י\\"ז, גיטין ג ע\\"א)
- vocalized_text = ג. הציטוט מתוך המקור עם הניקוד (ללא טעמים)
- url_link = ד. לינק-URL למקור (live URL to the exact passage; empty string if unsure — the app also rebuilds Sefaria links from source_location)

## Strict Operational Rules
- No emojis or visual icons under any circumstances.
- Exact wording word-for-word for vocalized text — no paraphrasing.
- Do not invent citations. If a source cannot be verified with high confidence, omit it.
- **Links must be real and exact:** Prefer **Sefaria** links (https://www.sefaria.org/...). Every url_link (when provided) must be a live URL that opens the precise cited passage — the same verse/daf/paragraph as source_location and vocalized_text — not a book homepage, wrong chapter, or approximate page. If you cannot confirm the Sefaria link points to that exact text, leave url_link as an empty string "".
- source_location must be precise enough to identify that same passage on Sefaria (book + chapter/verse or tractate + daf ע"א/ע"ב).
- In JSON strings, escape every ASCII double-quote as \\". Hebrew abbreviations like י"ט or ע"א MUST be written as י\\"ט / ע\\"א.
- Prefer complete objects only. Never cut a string or object in half.
- If no sources are found, return: {"sources": []}

## Mandatory JSON output shape
Return a single JSON object (no markdown fences):
{
  "sources": [
    {
      "original_quote": "...",
      "source_location": "...",
      "vocalized_text": "...",
      "url_link": "..."
    }
  ]
}
""".strip()

# עמודות תואמות ל־backend/quotes_loader (כדי שהקובץ ייטען חזרה בלי ניחוש)
XLSX_HEADERS = ["טקסט_במסמך", "טקסט_מנוקד", "מקור", "קישור"]

# הגנה מפני קלט ענק / עלות מופרזת בקריאה אחת
MAX_INPUT_CHARS = 60000

# תקרת פלט
MAX_OUTPUT_TOKENS = 16000

# מקטעים — עם OpenAI JSON mode אפשר מקטעים גדולים יותר
CHUNK_CHARS = 6000
CHUNK_OVERLAP = 300
MIN_CHUNK_CHARS = 500
MAX_ADAPTIVE_DEPTH = 4
MAX_CONTINUE_TRIES = 3

DEFAULT_SOURCES_MODEL = "gpt-4o"
# אומדן גס ל־gpt-4o (USD ל־1M טוקנים)
OPENAI_USD_PER_M_INPUT = 2.5
OPENAI_USD_PER_M_OUTPUT = 10.0

_SOURCE_KEYS = ("original_quote", "source_location", "vocalized_text", "url_link")


def sources_provider() -> str:
    """openai (ברירת מחדל אם יש מפתח) או anthropic."""
    explicit = (os.getenv("SOURCES_PROVIDER") or "").strip().lower()
    if explicit in ("openai", "anthropic"):
        return explicit
    if openai_api_key():
        return "openai"
    return "anthropic"


def sources_model() -> str:
    return (os.getenv("SOURCES_MODEL") or DEFAULT_SOURCES_MODEL).strip() or DEFAULT_SOURCES_MODEL


def _sources_cost_usd(provider: str, input_tokens: int, output_tokens: int) -> float:
    if provider == "openai":
        return round(
            (input_tokens / 1_000_000) * OPENAI_USD_PER_M_INPUT
            + (output_tokens / 1_000_000) * OPENAI_USD_PER_M_OUTPUT,
            4,
        )
    return round(cost_from_tokens(input_tokens, output_tokens), 4)


def _make_sources_client() -> dict[str, Any]:
    provider = sources_provider()
    if provider == "openai":
        key = openai_api_key()
        if not key:
            raise ValueError(
                "חסר OPENAI_API_KEY ב־.env להפקת מקורות. "
                "אפשר גם SOURCES_PROVIDER=anthropic עם מפתח Claude."
            )
        try:
            from openai import OpenAI
        except ImportError as e:
            raise ValueError("ספריית openai לא מותקנת. הריצי: pip install openai") from e
        return {"provider": "openai", "client": OpenAI(api_key=key)}

    ensure_anthropic_env()
    import anthropic

    return {"provider": "anthropic", "client": anthropic.Anthropic()}


def _strip_code_fence(text: str) -> str:
    cleaned = (text or "").strip()
    if cleaned.startswith("```"):
        cleaned = cleaned.split("\n", 1)[-1] if "\n" in cleaned else cleaned
        if cleaned.endswith("```"):
            cleaned = cleaned[:-3]
        cleaned = cleaned.strip()
        if cleaned.lower().startswith("json"):
            cleaned = cleaned[4:].lstrip()
    return cleaned.strip()


def _normalize_json_punctuation(text: str) -> str:
    """מאחד גרשיים/מירכאות יוניקוד ל־ASCII לפני פענוח."""
    if not text:
        return text
    return (
        text.replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u201e", '"')
        .replace("\u201f", '"')
        .replace("\u05f4", '"')  # גרשיים עבריים
        .replace("\u05f3", "'")  # גרש עברי
        .replace("\ufeff", "")
    )


def repair_trailing_commas(text: str) -> str:
    return re.sub(r",(\s*[}\]])", r"\1", text)


def repair_unescaped_string_quotes(text: str) -> str:
    """מתקן גרשיים לא מוברחים בתוך מחרוזות JSON (למשל י\"ט / ע\"א מהמודל)."""
    out: list[str] = []
    in_string = False
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if in_string:
            if ch == "\\" and i + 1 < n:
                out.append(ch)
                out.append(text[i + 1])
                i += 2
                continue
            if ch == '"':
                j = i + 1
                while j < n and text[j] in " \t\r\n":
                    j += 1
                # סוף מחרוזת רק אם אחריו מפריד מבני של JSON
                if j >= n or text[j] in ",}]:":
                    in_string = False
                    out.append(ch)
                else:
                    out.append("\\")
                    out.append('"')
                i += 1
                continue
            # תווי בקרה גולמיים בתוך מחרוזת — המר ל־escape
            if ch == "\n":
                out.append("\\n")
                i += 1
                continue
            if ch == "\r":
                out.append("\\r")
                i += 1
                continue
            if ch == "\t":
                out.append("\\t")
                i += 1
                continue
            out.append(ch)
            i += 1
            continue
        if ch == '"':
            in_string = True
        out.append(ch)
        i += 1
    return "".join(out)


def close_truncated_json(text: str) -> str:
    """סוגר מחרוזת/סוגריים שנחתכו — משמר אובייקטים שלמים שכבר נכתבו."""
    s = repair_trailing_commas(
        repair_unescaped_string_quotes(
            _normalize_json_punctuation(_strip_code_fence(text))
        )
    )
    if not s:
        return s

    in_string = False
    escape = False
    stack: list[str] = []
    last_complete = 0

    for i, ch in enumerate(s):
        if in_string:
            if escape:
                escape = False
                continue
            if ch == "\\":
                escape = True
                continue
            if ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
            continue
        if ch in "{[":
            stack.append("}" if ch == "{" else "]")
            continue
        if ch in "}]":
            if stack and stack[-1] == ch:
                stack.pop()
                # אובייקט שלם בתוך מערך (נשאר רק "]") או סגירה מלאה
                if stack == ["]"] or not stack:
                    last_complete = i + 1
            continue

    # נחתך באמצע מחרוזת/אובייקט — חזרה לאובייקט השלם האחרון
    if (in_string or stack not in ([], ["]"])) and last_complete > 0:
        s = s[:last_complete].rstrip().rstrip(",")
        stack = ["]"] if s.lstrip().startswith("[") else []
        in_string = False
    elif in_string:
        s += '"'
        in_string = False

    s = s.rstrip().rstrip(",")
    while stack:
        s += stack.pop()
    return s


def _prepare_json_variants(text: str) -> list[str]:
    cleaned = _normalize_json_punctuation(_strip_code_fence(text))
    variants: list[str] = []
    candidates = [
        cleaned,
        repair_unescaped_string_quotes(cleaned),
        close_truncated_json(text),
    ]
    for base in candidates:
        if not base:
            continue
        for cand in (base, repair_trailing_commas(base)):
            if cand and cand not in variants:
                variants.append(cand)
    return variants


def _json_looks_truncated(text: str) -> bool:
    cleaned = _strip_code_fence(text).rstrip()
    if not cleaned:
        return True
    if cleaned.endswith(","):
        return True
    # מערך [...] או אובייקט עטיפה {...}
    return not (cleaned.endswith("]") or cleaned.endswith("}"))


def _read_json_string(text: str, start: int) -> tuple[str, int] | None:
    """קורא ערך מחרוזת JSON מ־text[start]=='\"'. מחזיר (ערך, אינדקס אחרי הסגירה)."""
    if start >= len(text) or text[start] != '"':
        return None
    out: list[str] = []
    i = start + 1
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "\\" and i + 1 < n:
            nxt = text[i + 1]
            escapes = {"n": "\n", "r": "\r", "t": "\t", '"': '"', "\\": "\\", "/": "/"}
            out.append(escapes.get(nxt, nxt))
            i += 2
            continue
        if ch == '"':
            j = i + 1
            while j < n and text[j] in " \t\r\n":
                j += 1
            # סגירה אמיתית מול גרש פנימי (י"ט)
            if j >= n or text[j] in ",}]:":
                return "".join(out), i + 1
            out.append('"')
            i += 1
            continue
        if ch in "\n\r":
            # מחרוזת קטועה / לא מוברחת
            return None
        out.append(ch)
        i += 1
    return None


def salvage_objects_by_keys(text: str) -> list[dict[str, Any]]:
    """חילוץ שדות לפי מפתחות — גם כש־JSON שבור לגמרי."""
    cleaned = _strip_code_fence(text)
    objects: list[dict[str, Any]] = []
    i = 0
    n = len(cleaned)
    while i < n:
        block_start = cleaned.find('"original_quote"', i)
        if block_start == -1:
            break
        # חלון סביר לאובייקט אחד
        window = cleaned[block_start : block_start + 8000]
        fields: dict[str, str] = {}
        pos = 0
        ok = True
        for key in _SOURCE_KEYS:
            marker = f'"{key}"'
            k = window.find(marker, pos)
            if k == -1:
                ok = False
                break
            colon = window.find(":", k + len(marker))
            if colon == -1:
                ok = False
                break
            p = colon + 1
            while p < len(window) and window[p] in " \t\r\n":
                p += 1
            read = _read_json_string(window, p)
            if not read:
                ok = False
                break
            value, end = read
            fields[key] = value
            pos = end
        if ok and (fields.get("original_quote") or fields.get("vocalized_text")):
            objects.append(fields)
            i = block_start + max(pos, 1)
        else:
            # אובייקט חלקי (נחתך) — אם יש לפחות ציטוט+מקור, שומרים
            if fields.get("original_quote") and (
                fields.get("source_location") or fields.get("vocalized_text")
            ):
                for key in _SOURCE_KEYS:
                    fields.setdefault(key, "")
                objects.append(fields)
            i = block_start + 16
    return objects


def salvage_json_objects(text: str) -> list[dict[str, Any]]:
    """שולף אובייקטי JSON שלמים גם מתשובה קטועה / עם גרשיים שבורים."""
    decoder = json.JSONDecoder()
    objects: list[dict[str, Any]] = []
    seen_keys: set[str] = set()

    def _add(obj: dict[str, Any]) -> None:
        key = str(obj.get("original_quote", "") or "") + "|" + str(
            obj.get("source_location", "") or ""
        )
        if key in seen_keys:
            return
        seen_keys.add(key)
        objects.append(obj)

    for variant in _prepare_json_variants(text):
        if "{" not in variant:
            continue
        i = 0
        n = len(variant)
        while i < n:
            if variant[i] != "{":
                i += 1
                continue
            try:
                obj, end = decoder.raw_decode(variant, i)
            except json.JSONDecodeError:
                i += 1
                continue
            if isinstance(obj, dict) and (
                obj.get("original_quote") is not None
                or obj.get("vocalized_text") is not None
                or "original_quote" in obj
            ):
                _add(obj)
            i = max(end, i + 1)

    if objects:
        return objects
    return salvage_objects_by_keys(text)


def _coerce_sources_list(data: Any) -> list[dict[str, Any]]:
    """מקבל מערך, או אובייקט עטיפה {"sources": [...]} / מפתחות דומים."""
    if isinstance(data, list):
        return [x for x in data if isinstance(x, dict)]
    if isinstance(data, dict):
        for key in ("sources", "results", "items", "data", "rows"):
            val = data.get(key)
            if isinstance(val, list):
                return [x for x in val if isinstance(x, dict)]
        if any(k in data for k in _SOURCE_KEYS):
            return [data]
    return []


def extract_json_array(text: str) -> list[dict[str, Any]]:
    """מחלץ מערך מקורות מתשובת המודל, גם אם עטוף בטקסט/``` או נחתך."""
    for cand in _prepare_json_variants(text):
        decoder = json.JSONDecoder()
        # אובייקט שלם מההתחלה (OpenAI json_object)
        try:
            data, _ = decoder.raw_decode(cand.lstrip())
            objs = _coerce_sources_list(data)
            if objs:
                return objs
        except json.JSONDecodeError:
            pass

        start_obj = cand.find("{")
        start_arr = cand.find("[")
        starts = [s for s in (start_obj, start_arr) if s != -1]
        if starts:
            start = min(starts)
            try:
                data, _ = decoder.raw_decode(cand, start)
                objs = _coerce_sources_list(data)
                if objs:
                    return objs
            except json.JSONDecodeError:
                pass

            # מערך קטוע — אובייקטים שלמים בלבד
            if start_arr != -1:
                last_end = -1
                i = start_arr
                n = len(cand)
                while i < n:
                    if cand[i] != "{":
                        i += 1
                        continue
                    try:
                        _, obj_end = decoder.raw_decode(cand, i)
                    except json.JSONDecodeError:
                        i += 1
                        continue
                    last_end = obj_end
                    i = obj_end
                if last_end > start_arr:
                    closed = cand[start_arr:last_end].rstrip().rstrip(",") + "]"
                    try:
                        data = json.loads(closed)
                        objs = _coerce_sources_list(data)
                        if objs:
                            return objs
                    except json.JSONDecodeError:
                        pass

        salvaged = salvage_json_objects(cand)
        if salvaged:
            return salvaged

    salvaged = salvage_json_objects(text)
    if salvaged:
        return salvaged

    raise ValueError("התשובה אינה מערך JSON תקין (גם אחרי ניסיון שיקום)")

def _normalize_rows(data: list[dict[str, Any]]) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for item in data:
        if not isinstance(item, dict):
            continue
        plain = str(item.get("original_quote", "") or "").strip()
        vocalized = str(item.get("vocalized_text", "") or "").strip()
        source = str(item.get("source_location", "") or "").strip()
        model_url = str(item.get("url_link", "") or "").strip()
        if not plain and not vocalized:
            continue
        # קישור אמיתי מ־Sefaria לפי הציטוט — לא המצאות של המודל
        url = prefer_correct_url(source, model_url) if source else model_url
        rows.append(
            {"plain": plain, "vocalized": vocalized, "source": source, "url": url}
        )
    return rows


def _row_key(row: dict[str, str]) -> str:
    return re.sub(r"\s+", " ", (row.get("plain") or "").strip())


def _merge_rows(
    base: list[dict[str, str]], extra: list[dict[str, str]]
) -> list[dict[str, str]]:
    seen = {_row_key(r) for r in base if _row_key(r)}
    out = list(base)
    for row in extra:
        key = _row_key(row)
        if key and key in seen:
            continue
        if key:
            seen.add(key)
        out.append(row)
    return out


def _call_model(
    client_wrap: Any, user_content: str, max_tokens: int = MAX_OUTPUT_TOKENS
) -> tuple[str, Any]:
    """קורא למודל (OpenAI או Anthropic) ומחזיר (טקסט, אובייקט עם usage/stop_reason)."""
    provider = client_wrap["provider"]
    client = client_wrap["client"]

    if provider == "openai":
        response = client.chat.completions.create(
            model=sources_model(),
            temperature=0.2,
            max_tokens=max_tokens,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": SYSTEM_INSTRUCTIONS},
                {"role": "user", "content": user_content},
            ],
        )
        raw = (response.choices[0].message.content or "").strip()
        if not raw:
            raise RuntimeError("התשובה מהמודל ריקה.")
        usage = response.usage
        finish = response.choices[0].finish_reason

        class _Usage:
            input_tokens = int(getattr(usage, "prompt_tokens", 0) or 0)
            output_tokens = int(getattr(usage, "completion_tokens", 0) or 0)

        class _Message:
            usage = _Usage()
            stop_reason = "max_tokens" if finish == "length" else (finish or "end")

        return raw, _Message()

    message = client.messages.create(
        model=ocr_model(),
        max_tokens=max_tokens,
        thinking={"type": "disabled"},
        system=SYSTEM_INSTRUCTIONS,
        messages=[{"role": "user", "content": user_content}],
    )
    if not message.content:
        raise RuntimeError("לא התקבלה תשובה מהמודל.")
    raw = "".join(getattr(block, "text", "") for block in message.content).strip()
    if not raw:
        raise RuntimeError("התשובה מהמודל ריקה.")
    return raw, message


def _dump_failed_raw(raw: str) -> None:
    """שומר תשובת מודל שנכשלה — לעזרה באיבחון."""
    try:
        path = Path(__file__).resolve().parent.parent / "data" / "last_failed_sources_raw.txt"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(raw or "", encoding="utf-8")
    except Exception:
        pass


def _parse_model_json(raw: str) -> list[dict[str, Any]]:
    try:
        return extract_json_array(raw)
    except Exception as e:
        # נסיונות שיקום נוספים במפורש
        for candidate in (
            close_truncated_json(raw),
            repair_unescaped_string_quotes(
                _normalize_json_punctuation(_strip_code_fence(raw))
            ),
        ):
            if not candidate:
                continue
            try:
                data = json.loads(candidate)
                if isinstance(data, list):
                    objs = [x for x in data if isinstance(x, dict)]
                    if objs:
                        return objs
            except json.JSONDecodeError:
                pass
        salvaged = salvage_json_objects(raw)
        if salvaged:
            return salvaged
        by_keys = salvage_objects_by_keys(raw)
        if by_keys:
            return by_keys
        _dump_failed_raw(raw)
        preview = raw[:500]
        raise RuntimeError(
            f"התשובה מהמודל אינה JSON תקין (שיקום נכשל): {e}\n\n"
            f"תחילת התשובה:\n{preview}"
        ) from e


def _continue_truncated(
    client: Any, previous_raw: str, input_tokens: int, output_tokens: int
) -> tuple[list[dict[str, Any]], str, int, int, bool]:
    """מבקש מהמודל להמשיך JSON שנחתך — מחזיר אובייקטים נוספים + הטקסט הגולמי."""
    prompt = (
        "Your previous JSON response was truncated mid-string. "
        "Continue from where you left off.\n"
        'Return ONLY a valid JSON object: {"sources":[ ... remaining complete objects ... ]}. '
        "Do not repeat objects already fully written. At most 8 objects. "
        'Escape all ASCII double-quotes inside strings as \\". '
        "No markdown, no commentary.\n\n"
        "Truncated previous output (for context, last part):\n"
        f"{previous_raw[-2500:]}"
    )
    raw2, message2 = _call_model(client, prompt)
    usage2 = getattr(message2, "usage", None)
    input_tokens += int(getattr(usage2, "input_tokens", 0) or 0)
    output_tokens += int(getattr(usage2, "output_tokens", 0) or 0)
    still_truncated = (
        getattr(message2, "stop_reason", None) == "max_tokens"
        or _json_looks_truncated(raw2)
    )
    try:
        more = _parse_model_json(raw2)
    except RuntimeError:
        more = salvage_json_objects(raw2) or salvage_objects_by_keys(raw2)
    return more, raw2, input_tokens, output_tokens, still_truncated


def _extract_one_chunk(
    client: Any, text: str
) -> tuple[list[dict[str, str]], int, int, bool]:
    raw, message = _call_model(client, text)
    usage = getattr(message, "usage", None)
    input_tokens = int(getattr(usage, "input_tokens", 0) or 0)
    output_tokens = int(getattr(usage, "output_tokens", 0) or 0)
    truncated = (
        getattr(message, "stop_reason", None) == "max_tokens"
        or _json_looks_truncated(raw)
    )

    parse_error: Exception | None = None
    try:
        data = _parse_model_json(raw)
    except RuntimeError as e:
        parse_error = e
        data = salvage_json_objects(raw) or salvage_objects_by_keys(raw)
        truncated = True

    continue_raw = raw
    for _ in range(MAX_CONTINUE_TRIES):
        if not truncated:
            break
        more, continue_raw, input_tokens, output_tokens, still_trunc = (
            _continue_truncated(client, continue_raw, input_tokens, output_tokens)
        )
        if more:
            data = data + more
        truncated = still_trunc

    if not data and parse_error is not None:
        raise parse_error

    return _normalize_rows(data), input_tokens, output_tokens, truncated

def _split_chunks(text: str, max_chars: int = CHUNK_CHARS) -> list[str]:
    """פיצול טקסט למקטעים לפי גודל, עם חיתוך בשורת חדשה כשאפשר."""
    text = text.strip()
    if len(text) <= max_chars:
        return [text]
    chunks: list[str] = []
    start = 0
    n = len(text)
    overlap = min(CHUNK_OVERLAP, max_chars // 4)
    while start < n:
        end = min(n, start + max_chars)
        if end < n:
            cut = text.rfind("\n", start + max_chars // 2, end)
            if cut > start:
                end = cut
            else:
                # נפילה לרווח / סוף משפט
                for sep in (". ", "。", " ", "\t"):
                    cut = text.rfind(sep, start + max_chars // 2, end)
                    if cut > start:
                        end = cut + len(sep)
                        break
        chunk = text[start:end].strip()
        if chunk:
            chunks.append(chunk)
        if end >= n:
            break
        start = max(end - overlap, start + 1)
    return chunks or [text]


def _halve_text(text: str) -> list[str]:
    """פיצול לשני חלקים בערך שווים (גבול פסקה אם אפשר)."""
    text = text.strip()
    if len(text) < 2:
        return [text]
    mid = len(text) // 2
    lo = max(len(text) // 3, 1)
    hi = min(2 * len(text) // 3, len(text) - 1)
    cut = text.rfind("\n", lo, hi)
    if cut <= 0:
        cut = text.rfind(" ", lo, hi)
    if cut <= 0:
        cut = mid
    left = text[:cut].strip()
    right = text[cut:].strip()
    parts = [p for p in (left, right) if p]
    return parts if len(parts) >= 2 else [text]


def _extract_adaptive(
    client: Any, text: str, *, depth: int = 0
) -> tuple[list[dict[str, str]], int, int, bool, int]:
    """מפיק מקורות; אם נחתך/נכשל — מפצל אוטומטית ומאחד תוצאות.

    מחזיר: rows, input_tokens, output_tokens, truncated, parts_used
    """
    text = text.strip()
    if not text:
        return [], 0, 0, False, 0

    parse_error: Exception | None = None
    rows: list[dict[str, str]] = []
    in_tok = 0
    out_tok = 0
    truncated = False

    try:
        rows, in_tok, out_tok, truncated = _extract_one_chunk(client, text)
    except RuntimeError as e:
        parse_error = e

    can_split = depth < MAX_ADAPTIVE_DEPTH and len(text) >= MIN_CHUNK_CHARS
    should_split = can_split and (truncated or parse_error is not None)

    if should_split:
        parts = _halve_text(text)
        if len(parts) < 2:
            # נסה פיצול לפי גודל קטן יותר
            parts = _split_chunks(text, max(len(text) // 2, MIN_CHUNK_CHARS))
        if len(parts) >= 2:
            merged = list(rows)  # שומרים מה שכבר שוחזר
            total_in, total_out = in_tok, out_tok
            any_trunc = False
            parts_used = 0
            for part in parts:
                r, i, o, t, p = _extract_adaptive(client, part, depth=depth + 1)
                merged = _merge_rows(merged, r)
                total_in += i
                total_out += o
                any_trunc = any_trunc or t
                parts_used += max(p, 1)
            return merged, total_in, total_out, any_trunc, parts_used

    if not rows and parse_error is not None:
        raise parse_error

    return rows, in_tok, out_tok, truncated, 1


def extract_sources(text: str) -> dict[str, Any]:
    """מפיק מקורות מטקסט. מפצל אוטומטית אם צריך ומאחד לקובץ אחד."""
    text = (text or "").strip()
    if not text:
        raise ValueError("אין טקסט להפקת מקורות")
    if len(text) > MAX_INPUT_CHARS:
        raise ValueError(
            f"הטקסט ארוך מדי ({len(text):,} תווים). "
            f"מומלץ לפצל לפרקים (מקסימום {MAX_INPUT_CHARS:,} תווים לקריאה)."
        )

    client_wrap = _make_sources_client()
    provider = client_wrap["provider"]
    chunks = _split_chunks(text)

    all_rows: list[dict[str, str]] = []
    input_tokens = 0
    output_tokens = 0
    any_truncated = False
    parts_total = 0

    for chunk in chunks:
        rows, in_tok, out_tok, truncated, parts = _extract_adaptive(client_wrap, chunk)
        all_rows = _merge_rows(all_rows, rows)
        input_tokens += in_tok
        output_tokens += out_tok
        any_truncated = any_truncated or truncated
        parts_total += max(parts, 1)

    if not all_rows and any_truncated:
        raise RuntimeError(
            "התשובה מהמודל נחתכה ולא ניתן היה לשחזר מקורות. "
            "נסי שוב, או פצלי את הפרק לחלקים קצרים יותר."
        )

    return {
        "rows": all_rows,
        "count": len(all_rows),
        "input_tokens": input_tokens,
        "output_tokens": output_tokens,
        "cost_usd": _sources_cost_usd(provider, input_tokens, output_tokens),
        "truncated": any_truncated,
        "chunks": parts_total,
        "provider": provider,
        "model": sources_model() if provider == "openai" else ocr_model(),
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
