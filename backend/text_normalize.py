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


def find_all_normalized_positions(haystack: str, needle: str) -> list[tuple[int, int]]:
    norm_needle = normalize_for_match(needle)
    if not norm_needle or len(norm_needle) < 4:
        return []

    if needle in haystack:
        idx = haystack.find(needle)
        return [(idx, idx + len(needle))]

    results: list[tuple[int, int]] = []
    n = len(haystack)
    needle_len = len(norm_needle)
    for start in range(n):
        min_end = start + max(4, needle_len - 4)
        max_end = min(n + 1, start + needle_len + 30)
        for end in range(min_end, max_end):
            if normalize_for_match(haystack[start:end]) == norm_needle:
                results.append((start, end))
                break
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
    best_len = 0
    best_positions: list[tuple[int, int]] = []
    best_sub = ""

    for length in range(len(h_needle), effective_min - 1, -1):
        step = 1 if length <= 20 else max(1, length // 10)
        for i in range(0, len(h_needle) - length + 1, step):
            sub = h_needle[i : i + length]
            positions: list[tuple[int, int]] = []
            start = 0
            while True:
                idx = h_hay.find(sub, start)
                if idx == -1:
                    break
                span = _map_hebrew_span_to_original(
                    haystack, idx, idx + length, hay_map
                )
                if span:
                    positions.append(span)
                start = idx + 1
            if not positions:
                continue
            if length > best_len:
                best_len = length
                best_positions = positions
                best_sub = sub
            elif length == best_len:
                best_positions.extend(positions)
        if best_positions:
            break

    return best_positions, best_sub


def _strip_wrapping_quotes(text: str) -> str:
    text = text.strip()
    while len(text) >= 2 and text[0] in '"\'""' and text[-1] in '"\'""':
        text = text[1:-1].strip()
    return text


def find_fuzzy_hebrew_positions(haystack: str, needle: str) -> list[tuple[int, int]]:
    """התאמה גמישה לטקסט OCR — אותיות עבריות בסדר, גם עם פערים קטנים."""
    h_hay, hay_map = _build_hebrew_index_map(haystack)
    h_needle = hebrew_letters_only(needle)
    if len(h_needle) < 8 or not h_hay or not hay_map:
        return []

    needle_len = len(h_needle)
    min_match = max(8, int(needle_len * 0.65))
    best_span: tuple[int, int] | None = None
    best_score = 0

    for win_start in range(len(h_hay)):
        max_win = min(needle_len + 20, len(h_hay) - win_start)
        for win_len in range(min_match, max_win + 1):
            window = h_hay[win_start : win_start + win_len]
            matched = 0
            wi = 0
            for ch in h_needle:
                pos = window.find(ch, wi)
                if pos == -1:
                    break
                matched += 1
                wi = pos + 1
            if matched < min_match or matched <= best_score:
                continue
            span = _map_hebrew_span_to_original(
                haystack, win_start, win_start + win_len, hay_map
            )
            if span:
                best_score = matched
                best_span = span

    return [best_span] if best_span else []


def _collect_best_variant_matches(
    haystack: str, variants: list[str]
) -> tuple[list[tuple[int, int]], str, int]:
    best_positions: list[tuple[int, int]] = []
    best_variant = ""
    best_score = 0
    for variant in variants:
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
    """מחפש את הקטע הארוך ביותר מטקסט הטבלה שמופיע במסמך."""
    plain_text = _strip_wrapping_quotes(plain_text)

    positions, variant, _ = _collect_best_variant_matches(
        haystack, _fast_variants(plain_text)
    )
    if positions:
        return positions, variant

    positions, variant, _ = _collect_best_variant_matches(
        haystack, _slow_variants(plain_text)
    )
    if positions:
        return positions, variant

    h_positions, h_variant = find_longest_hebrew_substring_positions(haystack, plain_text)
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
