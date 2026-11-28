"""Persian/Arabic BiDi text normalization, script analysis, and punctuation repair."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from typing import Literal

# Invisible directional control characters that frequently break Word/PPTX rendering
# NOTE: U+200C (ZWNJ / نیم‌فاصله) and U+200D (ZWJ) are deliberately NOT stripped!
BIDI_CONTROL_CHARS = frozenset(
    {
        "\u200e",  # LRM
        "\u200f",  # RLM
        "\u202a",  # LRE
        "\u202b",  # RLE
        "\u202c",  # PDF
        "\u202d",  # LRO
        "\u202e",  # RLO
        "\u2066",  # LRI
        "\u2067",  # RLI
        "\u2068",  # FSI
        "\u2069",  # PDI
        "\ufeff",  # BOM inside runs
    }
)
_BIDI_CONTROL_RE = re.compile("[" + "".join(BIDI_CONTROL_CHARS) + "]")

_PERSIAN_CHAR_MAP = str.maketrans(
    {
        "\u064a": "\u06cc",  # Arabic Yeh ي -> Persian Yeh ی
        "\u0649": "\u06cc",  # Alef Maksura ى -> Persian Yeh ی
        "\u0643": "\u06a9",  # Arabic Kaf ك -> Persian Kaf ک
    }
)

# Leading broken list markers such as ".1 سلام" -> "1. سلام" or "-1 سلام" -> "1- سلام"
_LEADING_LIST_PUNCT_RE = re.compile(
    r"^(\s*)([.\-])([0-9\u06f0-\u06f9\u0660-\u0669]{1,3})(\s+\S)",
    re.MULTILINE,
)

# Inverted list marker parentheses like "الف( مورد" or "هـ( مورد" or "۱( مورد"
_LIST_MARKER_OPEN_PAREN_RE = re.compile(
    r"(^|[\n\r;؛:.\s])(الف|هـ|[ابپتثجچحخدذرزژسشصضطظعغفقکگلمنوهی]|[0-9\u06f0-\u06f9]{1,3})\((?=\s)"
)

# Valid RTL list marker closers like "الف)", "هـ)", "۱)", "2)" that must never be treated as stray ')'
_LIST_MARKER_CLOSE_PAREN_RE = re.compile(
    r"(?:^|[\n\r;؛:.\s])(الف|هـ|[ابپتثجچحخدذرزژسشصضطظعغفقکگلمنوهی]|[0-9\u06f0-\u06f9\u0660-\u0669]{1,3})(\))"
)

_BRACKET_PAIRS: tuple[tuple[str, str], ...] = (
    ("(", ")"),
    ("[", "]"),
    ("{", "}"),
    ("«", "»"),
)


@dataclass
class TextFixStats:
    """Counts of text-level repairs performed on a string or paragraph."""

    bidi_controls_removed: int = 0
    presentation_forms_normalized: int = 0
    persian_chars_normalized: int = 0
    punctuation_fixes: int = 0


def is_rtl_letter(ch: str) -> bool:
    """Return True if character is a strong RTL (Arabic/Persian/Hebrew) letter."""
    code = ord(ch)
    return (
        (0x0600 <= code <= 0x06FF and not (0x0660 <= code <= 0x0669) and not (0x06F0 <= code <= 0x06F9))
        or (0x0750 <= code <= 0x077F)
        or (0x08A0 <= code <= 0x08FF)
        or (0xFB50 <= code <= 0xFDFF)
        or (0xFE70 <= code <= 0xFEFF)
        or (0x0590 <= code <= 0x05FF)
    )


def is_ltr_letter(ch: str) -> bool:
    """Return True if character is a strong Latin/Cyrillic/Greek LTR letter."""
    if not ch.isalpha():
        return False
    return not is_rtl_letter(ch)


def count_script_chars(text: str) -> tuple[int, int]:
    """Return (rtl_letter_count, ltr_letter_count) for the given text."""
    rtl = 0
    ltr = 0
    for ch in text:
        if is_rtl_letter(ch):
            rtl += 1
        elif is_ltr_letter(ch):
            ltr += 1
    return rtl, ltr


def is_paragraph_rtl(text: str, preserve_pure_ltr: bool = True) -> bool:
    """Decide whether a paragraph should be treated as RTL.

    - Any paragraph containing Persian/Arabic letters is RTL (unless LTR dominates
      overwhelmingly? No: mixed Persian+English sentences are almost always Persian
      paragraphs quoting English terms, so presence of RTL letters means RTL!).
    - Empty/whitespace/punctuation-only paragraphs follow RTL (default document flow).
    - Paragraphs with Latin letters and zero RTL letters stay LTR when
      `preserve_pure_ltr=True`.
    """
    rtl_count, ltr_count = count_script_chars(text)
    if rtl_count > 0:
        return True
    if ltr_count > 0 and preserve_pure_ltr:
        return False
    return True


def is_arabic_presentation_form(ch: str) -> bool:
    """Return True for Arabic Presentation Forms A/B glyphs."""
    code = ord(ch)
    return (0xFB50 <= code <= 0xFDFF) or (0xFE70 <= code <= 0xFEFF)


def normalize_presentation_forms(text: str) -> tuple[str, int]:
    """Normalize Arabic Presentation Forms (e.g. ﺳﻼﻡ -> سلام) back to standard Unicode."""
    out: list[str] = []
    changed = 0
    for ch in text:
        if is_arabic_presentation_form(ch):
            norm = unicodedata.normalize("NFKC", ch)
            if norm != ch:
                changed += 1
            out.append(norm)
        else:
            out.append(ch)
    return "".join(out), changed


def strip_bidi_controls(text: str) -> tuple[str, int]:
    """Remove invisible BiDi control characters while preserving ZWNJ (U+200C)."""
    cleaned, count = _BIDI_CONTROL_RE.subn("", text)
    return cleaned, count


def normalize_persian_chars(text: str) -> tuple[str, int]:
    """Convert Arabic Yeh/Kaf variants to standard Persian ی/ک."""
    translated = text.translate(_PERSIAN_CHAR_MAP)
    if translated == text:
        return text, 0
    diffs = sum(1 for a, b in zip(text, translated) if a != b)
    return translated, diffs


def fix_unbalanced_brackets(text: str) -> tuple[str, int]:
    """Repair inverted bracket/quote pairs without touching valid nested/adjacent pairs.

    For example:
      - `)متن(` -> `(متن)`
      - `»متن«` -> `«متن»`
      - `(متن(` -> `(متن)`
      - `)متن)` -> `(متن)`
    Valid pairs like `(a)(b)` are untouched because each `(` matches its `)` cleanly.
    """
    chars = list(text)
    fixes = 0
    list_closer_indices = {m.start(2) for m in _LIST_MARKER_CLOSE_PAREN_RE.finditer(text)}

    for open_ch, close_ch in _BRACKET_PAIRS:
        if open_ch not in chars and close_ch not in chars:
            continue

        # Pass 1: Match valid open->close pairs using a stack.
        stack: list[int] = []
        unmatched_close: list[int] = []
        for idx, ch in enumerate(chars):
            if ch == open_ch:
                stack.append(idx)
            elif ch == close_ch:
                if open_ch == "(" and idx in list_closer_indices:
                    continue
                if stack:
                    stack.pop()
                else:
                    unmatched_close.append(idx)
        unmatched_open = stack

        # If there are unmatched closers followed by unmatched openers (e.g. )text( or »text«),
        # pair them up ONLY if there is RTL/Persian context nearby or non-code content between them.
        if unmatched_close and unmatched_open:
            used_open: set[int] = set()
            for c_idx in unmatched_close:
                # Find the nearest unmatched opener AFTER c_idx
                candidate = None
                for o_idx in unmatched_open:
                    if o_idx > c_idx and o_idx not in used_open:
                        candidate = o_idx
                        break
                if candidate is not None:
                    segment = "".join(chars[c_idx + 1 : candidate])
                    rtl_cnt, _ = count_script_chars(segment)
                    if rtl_cnt > 0 or open_ch == "«":
                        chars[c_idx] = open_ch
                        chars[candidate] = close_ch
                        used_open.add(candidate)
                        fixes += 1

        # Recompute unmatched positions after full swap pass for half-inverted cases like (text( or )text)
        stack = []
        unmatched_close = []
        for idx, ch in enumerate(chars):
            if ch == open_ch:
                stack.append(idx)
            elif ch == close_ch:
                if open_ch == "(" and idx in list_closer_indices:
                    continue
                if stack:
                    stack.pop()
                else:
                    unmatched_close.append(idx)
        unmatched_open = stack

        # Two consecutive unmatched openers "(متن(" -> "(متن)"
        i = 0
        while i + 1 < len(unmatched_open):
            first_idx = unmatched_open[i]
            second_idx = unmatched_open[i + 1]
            segment = "".join(chars[first_idx + 1 : second_idx])
            rtl_cnt, _ = count_script_chars(segment)
            if rtl_cnt > 0 and segment.strip():
                chars[second_idx] = close_ch
                fixes += 1
                i += 2
            else:
                i += 1

        # Two consecutive unmatched closers ")متن)" -> "(متن)"
        i = 0
        while i + 1 < len(unmatched_close):
            first_idx = unmatched_close[i]
            second_idx = unmatched_close[i + 1]
            segment = "".join(chars[first_idx + 1 : second_idx])
            rtl_cnt, _ = count_script_chars(segment)
            if rtl_cnt > 0 and segment.strip():
                chars[first_idx] = open_ch
                fixes += 1
                i += 2
            else:
                i += 1

    return "".join(chars), fixes


def fix_punctuation_in_text(text: str, is_rtl_context: bool = True) -> tuple[str, int]:
    """Repair inverted list markers, leading numbered list dots/hyphens, and inverted brackets."""
    if not is_rtl_context or not text:
        return text, 0

    fixes = 0
    current = text

    # Fix leading ".1 مقدمه" -> "1. مقدمه" / "-1 مورد" -> "1- مورد"
    def _leading_repl(m: re.Match[str]) -> str:
        nonlocal fixes
        fixes += 1
        return f"{m.group(1)}{m.group(3)}{m.group(2)}{m.group(4)}"

    current = _LEADING_LIST_PUNCT_RE.sub(_leading_repl, current)

    # Fix inverted list marker parenthesis like "الف( ..." -> "الف) ..."
    # Only replace if the '(' is not balanced by a ')' before end of line/sentence.
    def _list_paren_repl(m: re.Match[str]) -> str:
        nonlocal fixes
        prefix, marker = m.group(1), m.group(2)
        after = current[m.end() :]
        line_after = after.split("\n", 1)[0]
        if ")" not in line_after:
            fixes += 1
            return f"{prefix}{marker})"
        return m.group(0)

    current = _LIST_MARKER_OPEN_PAREN_RE.sub(_list_paren_repl, current)

    # Fix inverted brackets/guillemets
    current, bracket_fixes = fix_unbalanced_brackets(current)
    fixes += bracket_fixes

    return current, fixes


def clean_text(
    text: str,
    *,
    strip_bidi: bool = True,
    norm_presentation: bool = True,
    norm_persian: bool = True,
    fix_punct: bool = True,
    is_rtl_context: bool = True,
) -> tuple[str, TextFixStats]:
    """Apply enabled text cleaning transformations and return cleaned text + stats."""
    stats = TextFixStats()
    current = text

    if strip_bidi:
        current, stats.bidi_controls_removed = strip_bidi_controls(current)

    if norm_presentation:
        current, stats.presentation_forms_normalized = normalize_presentation_forms(current)

    if norm_persian:
        current, stats.persian_chars_normalized = normalize_persian_chars(current)

    if fix_punct:
        current, stats.punctuation_fixes = fix_punctuation_in_text(
            current, is_rtl_context=is_rtl_context
        )

    return current, stats


def split_run_by_direction(
    text: str,
) -> list[tuple[Literal["rtl", "ltr"], str]]:
    """Split a run's text into pure LTR spans vs RTL/neutral spans for Word.

    Why this is crucial for Persian OOXML documents:
    In Word, a run like ` (How should one live?).` that has NO `w:rtl` tag causes the
    leading space and trailing period `.` to be laid out inside the LTR directional
    span, moving the sentence-ending period to the wrong side of `(How should one live?)`.
    Conversely, putting `w:rtl` on `How should one live?` applies Complex Script font
    styling to English text and can disturb English punctuation.

    This splitter separates:
      - Leading/trailing neutral boundary tokens (spaces, sentence punctuation) -> `"rtl"`
      - Balanced English parentheticals/brackets like `(How should one live?)` or pure
        Latin tokens (including internal spaces/hyphens/slashes/dots like `v2.1`,
        `C++`, `foo-bar`, `https://example.com`) -> `"ltr"`
      - Pure Persian / punctuation / digits -> `"rtl"`
    """
    if not text:
        return []

    rtl_cnt, ltr_cnt = count_script_chars(text)
    if ltr_cnt == 0:
        return [("rtl", text)]
    if rtl_cnt == 0 and not any(ch in text for ch in " \t\n\r.،؛:!؟«»()[]{}"):
        return [("ltr", text)]

    # Tokenize into Latin-core runs (Latin letters + internal connectors/digits/inline punct)
    # vs RTL / boundary neutral spans.
    # Match an optional balanced parenthetical or bare Latin phrase:
    # First check simple pure-LTR with only outer whitespace/sentence-end punctuation.
    segments: list[tuple[Literal["rtl", "ltr"], str]] = []
    n = len(text)
    i = 0

    def _is_word_latin_start(idx: int) -> bool:
        return is_ltr_letter(text[idx])

    while i < n:
        # Case 1: Balanced parenthetical/bracket around pure Latin text, e.g. "(How should one live?)"
        if text[i] in "([{" and i + 1 < n:
            close_map = {"(": ")", "[": "]", "{": "}"}
            close_ch = close_map[text[i]]
            depth = 1
            j = i + 1
            has_ltr = False
            has_rtl = False
            while j < n and depth > 0:
                c = text[j]
                if c == text[i]:
                    depth += 1
                elif c == close_ch:
                    depth -= 1
                elif is_ltr_letter(c):
                    has_ltr = True
                elif is_rtl_letter(c):
                    has_rtl = True
                j += 1
            if depth == 0 and has_ltr and not has_rtl:
                segments.append(("ltr", text[i:j]))
                i = j
                continue

        # Case 2: Start of a Latin phrase (e.g. "How should one live?" or "Python 3.11" or "URL")
        if _is_word_latin_start(i):
            j = i
            last_ltr_end = i + 1
            while j < n:
                c = text[j]
                if is_rtl_letter(c):
                    break
                if c in "\n\r\t«»؛،؟":
                    break
                if is_ltr_letter(c) or c.isdigit():
                    last_ltr_end = j + 1
                    j += 1
                    continue
                # Internal English punctuation/spaces: keep if followed by more Latin/digits
                # (or trailing '?' / '!' / '+' / '#' belonging to English like C++ or How?)
                if c in " -_/:.&+@#'\"`~*+=?!,;()[]":
                    # Stop before closing bracket if we didn't open one in this Latin span
                    if c in ")]}" and text[i:j].count("(" if c == ")" else "[" if c == "]" else "{") <= text[i:j].count(c):
                        break
                    if c in "([{" and c == "(":
                        # Check if matching ')' exists before any RTL char
                        rest = text[j:]
                        close_pos = rest.find(")")
                        if close_pos == -1 or any(is_rtl_letter(x) for x in rest[:close_pos]):
                            break
                    # Check if '?' or '!' immediately ends an English question/exclamation
                    if c in "?!+#" and (j + 1 >= n or text[j + 1] in " \t\n\r.)]»؛،"):
                        # Keep '?' or '!' attached to the English phrase unless followed by Persian
                        # Actually check next non-space char
                        k = j + 1
                        while k < n and text[k] == " ":
                            k += 1
                        if k >= n or not is_rtl_letter(text[k]):
                            last_ltr_end = j + 1
                        else:
                            # Followed by Persian text (e.g. "چرا Python؟") -> trailing ? after space? No, no space.
                            # If English word + "?" + space + Persian: e.g. "Why?" inside Persian: keep '?' with English.
                            last_ltr_end = j + 1
                        j += 1
                        break
                    # Look ahead for more Latin/digits without hitting RTL
                    k = j + 1
                    found_more_latin = False
                    while k < n:
                        ck = text[k]
                        if is_rtl_letter(ck) or ck in "\n\r«»؛،؟":
                            break
                        if is_ltr_letter(ck) or ck.isdigit():
                            found_more_latin = True
                            break
                        if ck in " .,:;!?)]}":
                            if ck in ")]}":
                                break
                            k += 1
                            continue
                        k += 1
                    if found_more_latin:
                        j += 1
                        continue
                    break
                break
            segments.append(("ltr", text[i:last_ltr_end]))
            i = last_ltr_end
            continue

        # Case 3: RTL / neutral span until next Latin phrase or pure-Latin balanced group
        start = i
        while i < n:
            if _is_word_latin_start(i):
                break
            if text[i] in "([{" and i + 1 < n:
                close_map = {"(": ")", "[": "]", "{": "}"}
                close_ch = close_map[text[i]]
                depth = 1
                j = i + 1
                has_ltr = False
                has_rtl = False
                while j < n and depth > 0:
                    c = text[j]
                    if c == text[i]:
                        depth += 1
                    elif c == close_ch:
                        depth -= 1
                    elif is_ltr_letter(c):
                        has_ltr = True
                    elif is_rtl_letter(c):
                        has_rtl = True
                    j += 1
                if depth == 0 and has_ltr and not has_rtl:
                    break
            i += 1
        segments.append(("rtl", text[start:i]))

    # Merge adjacent segments with identical direction
    merged: list[tuple[Literal["rtl", "ltr"], str]] = []
    for direction, seg in segments:
        if not seg:
            continue
        if merged and merged[-1][0] == direction:
            merged[-1] = (direction, merged[-1][1] + seg)
        else:
            merged.append((direction, seg))
    return merged

