import re
import unicodedata

NIQQUD_RE = re.compile(r"[\u0591-\u05C7]")
WHITESPACE_RE = re.compile(r"\s+")
HEBREW_RE = re.compile(r"[\u0590-\u05FF]")
INVISIBLE_RE = re.compile(r"[\u200b-\u200d\ufeff]")


def strip_niqqud(text: str) -> str:
    return NIQQUD_RE.sub("", text)


def normalize_for_match(text: str) -> str:
    if not text:
        return ""
    text = unicodedata.normalize("NFC", text)
    text = INVISIBLE_RE.sub("", text)
    text = strip_niqqud(text)
    text = text.replace("\u00a0", " ")
    text = text.replace("\u2013", "-").replace("\u2014", "-")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = text.replace("\u05F3", "'").replace("\u05F4", '"')
    text = text.replace("״", '"').replace("׳", "'")
    text = text.replace("…", "...")
    text = WHITESPACE_RE.sub(" ", text).strip()
    return text


def hebrew_letters_only(text: str) -> str:
    return "".join(HEBREW_RE.findall(normalize_for_match(text)))


def might_contain_quote(haystack: str, plain_text: str) -> bool:
    """בדיקה מהירה — האם שווה לחפש בפסקה."""
    h_hay = hebrew_letters_only(haystack)
    h_needle = hebrew_letters_only(plain_text)
    if not h_needle or len(h_needle) < 6:
        return True
    if not h_hay:
        return False
    for size in (12, 8, 6):
        if len(h_needle) >= size:
            if h_needle[:size] in h_hay:
                return True
            if h_needle[-size:] in h_hay:
                return True
    step = max(1, len(h_needle) // 4)
    for i in range(0, max(1, len(h_needle) - 6), step):
        if h_needle[i : i + 6] in h_hay:
            return True
    return plain_text[:20] in haystack if len(plain_text) >= 10 else False


def _fast_variants(plain_text: str) -> list[str]:
    text = plain_text.strip()
    if not text:
        return []
    variants = [text]
    words = text.split()
    for n in (15, 12, 10, 8, 6, 4, 3):
        if len(words) > n:
            variants.append(" ".join(words[:n]))
            variants.append(" ".join(words[-n:]))
    for length in (120, 80, 50, 30, 20, 15):
        if len(text) > length:
            variants.append(text[:length])
            variants.append(text[-length:])
    return _unique_variants(variants)


def _slow_variants(plain_text: str) -> list[str]:
    text = plain_text.strip()
    words = text.split()
    variants: list[str] = []
    for win in (12, 10, 8, 6, 4):
        if len(words) >= win:
            for i in range(len(words) - win + 1):
                variants.append(" ".join(words[i : i + win]))
    hebrew = hebrew_letters_only(text)
    if len(hebrew) > 30:
        variants.append(hebrew[:30])
        variants.append(hebrew[-30:])
    if len(hebrew) > 50:
        variants.append(hebrew[:50])
        variants.append(hebrew[-50:])
    return _unique_variants(variants)


def _unique_variants(variants: list[str]) -> list[str]:
    seen: set[str] = set()
    unique: list[str] = []
    for v in variants:
        n = normalize_for_match(v)
        h = hebrew_letters_only(v)
        key = h if len(h) >= 6 else n
        if key and key not in seen and len(key) >= 4:
            seen.add(key)
            unique.append(v)
    return unique


def search_variants(plain_text: str) -> list[str]:
    return _fast_variants(plain_text) + _slow_variants(plain_text)


def _build_hebrew_index_map(text: str) -> tuple[str, list[int]]:
    chars: list[str] = []
    indices: list[int] = []
    for i, ch in enumerate(text):
        base = strip_niqqud(ch)
        if base and HEBREW_RE.match(base):
            chars.append(base)
            indices.append(i)
    return "".join(chars), indices


def _map_hebrew_span_to_original(
    _text: str, h_start: int, h_end: int, index_map: list[int]
) -> tuple[int, int] | None:
    if h_start < 0 or h_end > len(index_map) or h_start >= h_end:
        return None
    return index_map[h_start], index_map[h_end - 1] + 1


def _build_normalized_index_map(text: str) -> tuple[str, list[int]]:
    """בונה מחרוזת מנורמלת + מפת אינדקסים למקור — לחיפוש מהיר O(n)."""
    if not text:
        return "", []
    text = unicodedata.normalize("NFC", text)
    chars: list[str] = []
    indices: list[int] = []
    prev_space = False
    for i, ch in enumerate(text):
        if INVISIBLE_RE.match(ch) or NIQQUD_RE.match(ch):
            continue
        if ch in "\u00a0\t\r\n\f\v ":
            if chars and not prev_space:
                chars.append(" ")
                indices.append(i)
                prev_space = True
            continue
        mapped = (
            ch.replace("\u2013", "-")
            .replace("\u2014", "-")
            .replace("\u201c", '"')
            .replace("\u201d", '"')
            .replace("\u05F3", "'")
            .replace("\u05F4", '"')
            .replace("״", '"')
            .replace("׳", "'")
            .replace("…", ".")
        )
        chars.append(mapped)
        indices.append(i)
        prev_space = False

    # trim spaces
    while chars and chars[0] == " ":
        chars.pop(0)
        indices.pop(0)
    while chars and chars[-1] == " ":
        chars.pop()
        indices.pop()
    return "".join(chars), indices


def find_all_normalized_positions(haystack: str, needle: str) -> list[tuple[int, int]]:
    """חיפוש מנורמל מהיר — בלי לולאת O(n×window) עם normalize על כל חלון."""
    norm_needle = normalize_for_match(needle)
    if not norm_needle or len(norm_needle) < 4:
        return []

    if needle in haystack:
        results = []
        pos = 0
        while True:
            idx = haystack.find(needle, pos)
            if idx < 0:
                break
            results.append((idx, idx + len(needle)))
            pos = idx + 1
        return results

    hay_norm, hay_map = _build_normalized_index_map(haystack)
    if not hay_norm or not hay_map or norm_needle not in hay_norm:
        # נסיון שני: אותיות עבריות בלבד
        return _find_via_hebrew_letters(haystack, needle)

    results: list[tuple[int, int]] = []
    start = 0
    nlen = len(norm_needle)
    while True:
        idx = hay_norm.find(norm_needle, start)
        if idx < 0:
            break
        orig_start = hay_map[idx]
        orig_end = hay_map[idx + nlen - 1] + 1
        results.append((orig_start, orig_end))
        start = idx + 1
    return results


def _find_via_hebrew_letters(haystack: str, needle: str) -> list[tuple[int, int]]:
    h_hay, hay_map = _build_hebrew_index_map(haystack)
    h_needle = hebrew_letters_only(needle)
    if len(h_needle) < 4 or not h_hay or h_needle not in h_hay:
        return []
    results: list[tuple[int, int]] = []
    start = 0
    nlen = len(h_needle)
    while True:
        idx = h_hay.find(h_needle, start)
        if idx < 0:
            break
        span = _map_hebrew_span_to_original(haystack, idx, idx + nlen, hay_map)
        if span:
            results.append(span)
        start = idx + 1
    return results


def find_hebrew_positions(haystack: str, needle: str) -> list[tuple[int, int]]:
    positions, _ = find_longest_hebrew_substring_positions(haystack, needle)
    return positions


def find_longest_hebrew_substring_positions(
    haystack: str, needle: str, min_len: int = 8
) -> tuple[list[tuple[int, int]], str]:
    """מוצא את הקטע הארוך ביותר מטקסט הטבלה שמופיע במסמך (גם באמצע פסוק)."""
    h_hay, hay_map = _build_hebrew_index_map(haystack)
    h_needle = hebrew_letters_only(needle)
    if len(h_needle) < min_len or not h_hay or not hay_map:
        return [], ""

    effective_min = min(min_len, len(h_needle))
    # נסה קודם את המחרוזת המלאה, אחר כך חצאים/שלישים — בלי לולאה על כל אורך
    candidates: list[str] = [h_needle]
    for frac in (0.9, 0.8, 0.7, 0.6):
        cut = max(effective_min, int(len(h_needle) * frac))
        if cut < len(h_needle):
            candidates.append(h_needle[:cut])
            candidates.append(h_needle[-cut:])
    # כמה חלונות מאמצע — מוגבל מאוד
    if len(h_needle) > 24:
        mid = len(h_needle) // 2
        win = max(effective_min, len(h_needle) // 2)
        candidates.append(h_needle[max(0, mid - win // 2) : mid + win // 2])

    seen: set[str] = set()
    for sub in candidates:
        if len(sub) < effective_min or sub in seen:
            continue
        seen.add(sub)
        idx = h_hay.find(sub)
        if idx < 0:
            continue
        positions: list[tuple[int, int]] = []
        start = 0
        while True:
            idx = h_hay.find(sub, start)
            if idx == -1:
                break
            span = _map_hebrew_span_to_original(
                haystack, idx, idx + len(sub), hay_map
            )
            if span:
                positions.append(span)
            start = idx + 1
            if len(positions) >= 8:
                break
        if positions:
            return positions, sub

    return [], ""


def _strip_wrapping_quotes(text: str) -> str:
    text = text.strip()
    while len(text) >= 2 and text[0] in '"\'""' and text[-1] in '"\'""':
        text = text[1:-1].strip()
    return text


def find_fuzzy_hebrew_positions(haystack: str, needle: str) -> list[tuple[int, int]]:
    """התאמה גמישה קלה — בלי לולאת O(n²) הישנה."""
    h_hay, hay_map = _build_hebrew_index_map(haystack)
    h_needle = hebrew_letters_only(needle)
    if len(h_needle) < 10 or not h_hay or not hay_map:
        return []

    # חפש את 12 האותיות הראשונות / האחרונות בלבד
    for piece in (h_needle[:12], h_needle[-12:], h_needle[:16], h_needle[-16:]):
        if len(piece) < 8:
            continue
        idx = h_hay.find(piece)
        if idx < 0:
            continue
        # הרחב קדימה ככל שמתאים
        matched = len(piece)
        hi = idx + len(piece)
        ni = len(piece) if piece == h_needle[: len(piece)] else -1
        if piece == h_needle[: len(piece)]:
            for ch in h_needle[len(piece) :]:
                if hi >= len(h_hay):
                    break
                # חפש את האות בחלון קטן קדימה
                pos = h_hay.find(ch, hi, min(len(h_hay), hi + 3))
                if pos < 0:
                    break
                hi = pos + 1
                matched += 1
            if matched >= max(8, int(len(h_needle) * 0.55)):
                span = _map_hebrew_span_to_original(haystack, idx, hi, hay_map)
                if span:
                    return [span]
        else:
            span = _map_hebrew_span_to_original(
                haystack, idx, idx + len(piece), hay_map
            )
            if span:
                return [span]
    return []


def _collect_best_variant_matches(
    haystack: str, variants: list[str]
) -> tuple[list[tuple[int, int]], str, int]:
    best_positions: list[tuple[int, int]] = []
    best_variant = ""
    best_score = 0
    # מגבילים מספר וריאציות לבדיקה
    for variant in variants[:20]:
        positions = find_all_normalized_positions(haystack, variant)
        if not positions:
            continue
        score = len(normalize_for_match(variant))
        if score > best_score:
            best_score = score
            best_positions = positions
            best_variant = variant
    return best_positions, best_variant, best_score


def find_best_positions(haystack: str, plain_text: str) -> tuple[list[tuple[int, int]], str]:
    """מחפש קודם התאמה מלאה של הציטוט, ורק אח״כ וריאציות חלקיות."""
    plain_text = _strip_wrapping_quotes(plain_text)
    if not plain_text or not haystack:
        return [], plain_text

    # 1) הציטוט המלא
    full = find_all_normalized_positions(haystack, plain_text)
    if full:
        return full, plain_text

    h_full = hebrew_letters_only(plain_text)
    if len(h_full) >= 8:
        h_positions, h_variant = find_longest_hebrew_substring_positions(
            haystack, plain_text, min_len=max(8, int(len(h_full) * 0.85))
        )
        if h_positions and len(hebrew_letters_only(h_variant or "")) >= int(
            len(h_full) * 0.85
        ):
            return h_positions, plain_text

    # 2) וריאציות מהירות בלבד (בלי slow המייצר עשרות חלונות)
    positions, variant, _ = _collect_best_variant_matches(
        haystack, _fast_variants(plain_text)
    )
    if positions:
        return positions, variant

    # 3) עברי חלקי + fuzzy קל
    h_positions, h_variant = find_longest_hebrew_substring_positions(
        haystack, plain_text, min_len=8
    )
    if h_positions:
        return h_positions, h_variant or plain_text

    positions = find_fuzzy_hebrew_positions(haystack, plain_text)
    if positions:
        return positions, plain_text
    return [], plain_text


def is_partial_match(matched_text: str, plain_text: str) -> bool:
    matched = len(normalize_for_match(matched_text))
    full = len(normalize_for_match(plain_text))
    if full == 0:
        return False
    return matched < full * 0.85


def _spans_overlap(a_start: int, a_end: int, b_start: int, b_end: int) -> bool:
    return a_start < b_end and b_start < a_end


def expand_replacement_span(
    haystack: str, start: int, end: int, plain_text: str
) -> tuple[int, int]:
    """מרחיב את טווח ההחלפה לציטוט המלא מהטבלה — כדי שלא יישאר טקסט מקורי."""
    plain = _strip_wrapping_quotes((plain_text or "").strip())
    if not plain or not haystack or start < 0 or end <= start:
        return start, end

    # 1) הופעה מדויקת של כל הטקסט מהטבלה
    exact_hits: list[tuple[int, int]] = []
    pos = 0
    while True:
        idx = haystack.find(plain, pos)
        if idx < 0:
            break
        exact_hits.append((idx, idx + len(plain)))
        pos = idx + 1
    for s, e in exact_hits:
        if _spans_overlap(s, e, start, end):
            return s, e
    if len(exact_hits) == 1:
        return exact_hits[0]

    # 2) התאמה מנורמלת של הציטוט המלא
    norm_hits = find_all_normalized_positions(haystack, plain)
    overlapping = [p for p in norm_hits if _spans_overlap(p[0], p[1], start, end)]
    if overlapping:
        return max(overlapping, key=lambda p: p[1] - p[0])
    if len(norm_hits) == 1:
        return norm_hits[0]

    # 3) רצף האותיות העבריות הארוך ביותר מהציטוט המלא
    min_len = max(6, int(len(hebrew_letters_only(plain)) * 0.55))
    h_positions, _ = find_longest_hebrew_substring_positions(
        haystack, plain, min_len=min_len
    )
    best = (start, end)
    best_len = end - start
    for s, e in h_positions:
        length = e - s
        if length > best_len and _spans_overlap(s, e, start, end):
            best = (s, e)
            best_len = length
    if best != (start, end):
        return best

    # 4) אם יש מופע עברי יחיד ארוך מספיק — גם בלי חפיפה מדויקת
    long_enough = [
        (s, e)
        for s, e in h_positions
        if (e - s) >= max(best_len, int(len(hebrew_letters_only(plain)) * 0.7))
    ]
    if len(long_enough) == 1:
        return long_enough[0]

    return start, end
