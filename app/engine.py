# -*- coding: utf-8 -*-
"""
Core offline verification engine:
- Level 1: qa.json fuzzy + strict negation/sign/number guard
- Level 2: Local RAG over data/books (BM25) + LLM with mandatory quote verification
- Level 3: Two-pass LLM reasoning + self-critique
"""

from __future__ import annotations

import difflib
import json
import logging
import re
import urllib.error
import urllib.request
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    from rapidfuzz import fuzz as _rf_fuzz
except ImportError:
    _rf_fuzz = None

try:
    from rank_bm25 import BM25Okapi
except ImportError:
    BM25Okapi = None

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    import docx  # python-docx
except ImportError:
    docx = None

logger = logging.getLogger("qa_engine")

LOCAL_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


NEGATION_WORDS = {
    "не", "нет", "кроме", "неверно", "неверный", "неверные", "неверным",
    "неправильно", "неправильный", "неправильные", "ошибочно", "ошибочный",
    "исключением", "исключая", "без", "отсутствует", "нельзя", "запрещено",
    "никогда", "невозможно", "not", "no", "never", "except", "false", "incorrect",
    "without", "cannot", "invalid"
}

SOURCE_LABELS = {
    "b": "б",
    "k": "к",
    "i": "и",
}

DASH_TRANS = str.maketrans({
    "\u2013": "-",  # en-dash
    "\u2014": "-",  # em-dash
    "\u2212": "-",  # minus sign
    "\u2010": "-",  # hyphen
    "\u2011": "-",  # non-breaking hyphen
    "\u00a0": " ",  # nbsp
    "ё": "е",
    "Ё": "Е",
    "«": '"',
    "»": '"',
    "“": '"',
    "”": '"',
    "’": "'",
})

OPTION_PREFIX_RE = re.compile(
    r"^\s*(?:"
    r"[\(\[]?\s*(?:\d{1,2}|[a-zA-Zа-яА-ЯёЁ]{1,2})\s*\)"
    r"|[\(\[]?\s*(?:\d{1,2}|[a-zA-Zа-яА-ЯёЁ])\s*[\.\:\]]"
    r"|\(\s*\)"
    r"|[\-\*\•\◦\▪\☐\☑\○\●\©\®\◎\◉\◯]"
    r")\s+"
)

RADIO_ZERO_PREFIX_RE = re.compile(r"^\s*[0OoОо]\s+(?=[^\d\s])")

Q_CLOSING_BOUNDARY_RE = re.compile(
    r"(?:"
    r"будет\s+верным"
    r"|будет\s+выдано"
    r"|будут\s+выведены\s+значения"
    r"|определить\s+значения"
    r"|найдите\s+значение"
    r"|объяснение\s+ошибки"
    r"|будет\s+получено"
    r"|после\s+обращения\s+к\s+функции"
    r"|каковы\s+будут\s+значения"
    r"|следующая\s+инструкция"
    r"|определение\s+функции-члена\s+класса"
    r"|значения\s+элементов\s+структуры"
    r")",
    re.IGNORECASE,
)

Q_CODE_ABOVE_OPTIONS_RE = re.compile(
    r"(?:"
    r"результат\s+(?:работы|выполнения)"
    r"|после\s+выполнения\s+(?:следующего\s+кода|инструкций|кода)"
    r"|каково\s+значение\s+переменной"
    r"|определить\s+значение\s+переменной"
    r"|найти\s+значени[ея]\s+(?:переменной|[A-Z]\s+и\s+[A-Z])"
    r"|значение\s+переменной"
    r"|дан\s+фрагмент\s+программы"
    r")",
    re.IGNORECASE,
)

CPP_CODE_LINE_RE = re.compile(
    r"^\s*(?:#include\b|using\s+namespace\b|(?:int|float|double|char|void|bool|unsigned|long|short|const|struct|class|extern|FILE)\b"
    r"|(?:for|while|do|if|else|switch|case|default|return|cout|printf|fscanf|fread|main)\b"
    r"|(?:public|private|protected)\s*:|/\*|//|[{}])"
    r"|(?:;\s*$|\{\s*$|^\s*\}\s*;?\s*$|\breturn\b|\bcout\s*<<|\bprintf\s*\()"
)

MULTILINE_OPT_CONT_RE = re.compile(r"^\s*(?:[A-Za-z_]\w*\s*::|[{}]|\b(?:else|return)\b)")

LATIN_TO_CYR_TRANS = str.maketrans({
    "a": "а", "c": "с", "e": "е", "o": "о", "p": "р", "x": "х", "y": "у",
    "A": "А", "B": "В", "C": "С", "E": "Е", "H": "Н", "K": "К",
    "M": "М", "O": "О", "P": "Р", "T": "Т", "X": "Х",
})
MIXED_WORD_RE = re.compile(r"[A-Za-zА-Яа-яЁё]+")
HAS_CYR_RE = re.compile(r"[А-Яа-яЁё]")
HAS_LAT_RE = re.compile(r"[A-Za-z]")

UI_NAV_HEADER_RE = re.compile(
    r"^[\s<>«»‹›←→\[\]\(\)|/\\vV^▾▼▴▲•·\-–—]*вопрос\s*(?:[№#Nn]\.?\s*)?\d{1,4}"
    r"(?:\s*(?:из|/)\s*\d{1,4})?"
    r"[\s<>«»‹›←→\[\]\(\)|/\\vV^▾▼▴▲•·\-–—.:]*$",
    re.IGNORECASE,
)

UI_PAGINATION_CLEAN_RE = re.compile(r"[\s\d.,;:|/\\\-–—•·…<>«»‹›←→\[\]\(\)▾▼▴▲^]+")

NUMBER_TOKEN_RE = re.compile(r"(?<![A-Za-zА-Яа-я0-9_])([+-]?\d+(?:[.,/]\d+)?)(?![A-Za-zА-Яа-я0-9_])")
MATH_OP_RE = re.compile(r"(?:!=|==|<=|>=|->|::|<<|>>|\^|\+|-|\*)")

OCR_INITIAL_MAP = {"3": "З", "0": "О", "4": "Ч"}
OCR_MID_INITIAL_RE = re.compile(
    r"(?P<prefix>[\s(\[\"«„'–—-]|[А-ЯЁ]\.)(?P<digit>[304])\.(?=\s*(?:[А-ЯЁ]\.\s*)?[А-ЯЁ][а-яё]{2,})"
)
OCR_LEAD_ZERO_INITIAL_RE = re.compile(
    r"^(?P<prefix>\s*)0\.(?=\s*(?:[А-ЯЁ]\.\s*)?[А-ЯЁ][а-яё]{2,})"
)
OCR_LEAD_34_INITIAL_RE = re.compile(
    r"^(?P<prefix>\s*)(?P<digit>[34])\.(?=\s*(?:[А-ЯЁ]\.\s*)?[А-ЯЁ][а-яё]{2,})"
)


@dataclass
class EngineResult:
    status: str           # "ok" or "doubt"
    source: str           # "b" (base), "k" (books), "i" (llm), "?" (doubt)
    option_index: Optional[int] = None   # 1-based index among visible options
    option_text: str = ""
    reason_code: str = "" # "н" (no option), "з" (sign/neg), "р" (llm conflict), "т" (bad text), "д" (ambiguous), "" (general)
    debug_info: str = ""

    def format_overlay(self, mode: str = "micro") -> str:
        if self.status != "ok":
            return f"?{self.reason_code}" if self.reason_code else "?"
        src_char = SOURCE_LABELS.get(self.source, self.source)
        if self.option_index is None:
            if not self.option_text:
                return f"?{self.reason_code}" if self.reason_code else "?"
            code = src_char
        else:
            code = f"{self.option_index}{src_char}"
        if (mode == "short" or self.option_index is None) and self.option_text:
            clean_opt = " ".join(self.option_text.strip().split())
            if clean_opt:
                if len(clean_opt) <= 20:
                    return f"{code} {clean_opt}"
                words = clean_opt.split()
                snippet = " ".join(words[:2])
                if len(snippet) > 20:
                    snippet = words[0][:20] if len(words[0]) >= 4 else snippet[:20].rstrip()
                return f"{code} {snippet}"
        return code


def _strip_option_prefix(text: str) -> str:
    if not text:
        return ""
    s = OPTION_PREFIX_RE.sub("", text).strip()
    s = RADIO_ZERO_PREFIX_RE.sub("", s).strip()
    return s


def _normalize_cpp_option_symbol(text: str) -> str:
    s = _strip_option_prefix(text).strip()
    s = s.replace("`", " ")
    s = re.sub(r"<\s+<", "<<", s)
    s = re.sub(r">\s+>", ">>", s)
    s = re.sub(r"([=><!])\s+=", r"\1=", s)
    if s == "«":
        return "<<"
    if s == "»":
        return ">>"
    if s in {"˜", "∼", "〜", "～"}:
        return "~"
    return s


def normalize_text(text: str, strip_prefix: bool = False) -> str:
    if not text:
        return ""
    s = text.strip()
    if strip_prefix:
        s = _normalize_cpp_option_symbol(s)
    s = re.sub(r"</?br\s*/?>", " ", s, flags=re.IGNORECASE)
    s = s.translate(DASH_TRANS).strip()
    s = s.replace("`", " ")
    s = re.sub(r"<\s+<", "<<", s)
    s = re.sub(r">\s+>", ">>", s)
    s = re.sub(r"([=><!])\s+=", r"\1=", s)
    s = re.sub(r"\s+", " ", s)
    return s.lower().strip()


def normalize_strict(text: str) -> str:
    """Strict normalization for short answers / numbers / code."""
    s = normalize_text(text, strip_prefix=True)
    s = re.sub(r"\s*([+\-*/=^])\s*", r"\1", s)
    if re.search(r"[a-zа-я0-9]", s):
        s = s.rstrip(".,;:")
    return s


def fuzzy_ratio(a: str, b: str) -> float:
    if not a and not b:
        return 100.0
    if not a or not b:
        return 0.0
    if _rf_fuzz is not None:
        return float(_rf_fuzz.ratio(a, b))
    return difflib.SequenceMatcher(None, a, b).ratio() * 100.0


def fuzzy_token_sort(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    if _rf_fuzz is not None:
        return float(_rf_fuzz.token_sort_ratio(a, b))
    sa = " ".join(sorted(a.split()))
    sb = " ".join(sorted(b.split()))
    return difflib.SequenceMatcher(None, sa, sb).ratio() * 100.0


def fuzzy_partial(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    if _rf_fuzz is not None:
        return float(_rf_fuzz.partial_ratio(a, b))
    short, long_s = (a, b) if len(a) <= len(b) else (b, a)
    if short in long_s:
        return 100.0
    m = difflib.SequenceMatcher(None, short, long_s)
    best = 0.0
    for block in m.get_matching_blocks():
        start = max(0, block.b - block.a)
        window = long_s[start:start + len(short)]
        score = difflib.SequenceMatcher(None, short, window).ratio() * 100.0
        if score > best:
            best = score
    return best


def extract_negations(text: str) -> List[str]:
    norm = normalize_text(text)
    tokens = re.findall(r"[a-zа-я0-9]+", norm)
    return sorted(t for t in tokens if t in NEGATION_WORDS)


def _fix_latin_homoglyphs(text: str) -> str:
    """Replace Latin lookalikes with Cyrillic ONLY inside mixed-script words."""
    if not text:
        return ""

    def _repl(match: re.Match) -> str:
        word = match.group(0)
        if HAS_CYR_RE.search(word) and HAS_LAT_RE.search(word):
            return word.translate(LATIN_TO_CYR_TRANS)
        return word

    return MIXED_WORD_RE.sub(_repl, text)


def _fix_ocr_initials(text: str) -> str:
    """Fix common OCR confusions in Russian initials (3.->З., 0.->О., 4.->Ч.) before surnames."""
    if not text:
        return ""
    s = OCR_LEAD_ZERO_INITIAL_RE.sub(r"\g<prefix>О.", text)
    s = OCR_MID_INITIAL_RE.sub(
        lambda m: f"{m.group('prefix')}{OCR_INITIAL_MAP[m.group('digit')]}.",
        s,
    )
    return s


def _fix_leading_ocr_initial_for_base(q_screen: str, q_base: str) -> str:
    """Resolve leading '3.' / '4.' as 'З.' / 'Ч.' only when matching candidate initials in q_base."""
    m = OCR_LEAD_34_INITIAL_RE.match(q_screen)
    if not m:
        return q_screen
    letter = OCR_INITIAL_MAP[m.group("digit")]
    candidate = OCR_LEAD_34_INITIAL_RE.sub(
        lambda mt: f"{mt.group('prefix')}{letter}.",
        q_screen,
        count=1,
    )
    m_word = re.match(r"^\s*[ЗЧ]\.\s*(?:[А-ЯЁ]\.\s*)?([А-ЯЁ][а-яё]{2,})", candidate)
    if m_word:
        surname_stem = m_word.group(1)[:4].translate(DASH_TRANS)
        base_norm = q_base.translate(DASH_TRANS)
        initial_pat = re.compile(
            rf"(?:^|[\s(\[\"«„'–—-]){letter}\.\s*(?:[А-ЯЁ]\.\s*)?{re.escape(surname_stem)}",
            re.IGNORECASE,
        )
        if initial_pat.search(base_norm):
            return candidate
    return q_screen


def _fix_ocr_cpp_code_digits(q_screen: str, q_base: str) -> str:
    """Fix obvious OCR S->5 and comma->dot confusions in C++ code contexts."""
    s = q_screen
    s = re.sub(r"(?<![A-Za-z0-9_])5\.(?=[A-Za-z_])", "S.", s)
    s = re.sub(r"(?<![A-Za-z0-9_])5\s*\(", "S(", s)
    s = re.sub(r"\bV5\b", "VS", s)
    s = re.sub(r"\(\s*5\s*,", "( S,", s)
    s = re.sub(r"\(\s*5\s*\)", "( S )", s)
    s = re.sub(r",\s*5\s*\)", ", S )", s)
    if re.search(r"(?<![A-Za-z0-9_])S\s*:", q_base):
        s = re.sub(r"(?<![A-Za-z0-9_])5\s*:", "S:", s)
    if re.search(r"(?<![A-Za-z0-9_])S(?![A-Za-z0-9_])", q_base):
        s = re.sub(r"\b(int|double|float|char|short|long|unsigned|bool)\s+5\s*;", r"\1 S;", s)
        s = re.sub(r"(?<![A-Za-z0-9_])5\s*=(?!=)", "S =", s)

    def _dot_to_comma(m: re.Match) -> str:
        a, b = m.group(1), m.group(2)
        if re.search(rf"(?<!\d){re.escape(a)}\s*,\s*{re.escape(b)}(?!\d)", q_base):
            return f"{a}, {b}"
        return m.group(0)

    s = re.sub(r"(?<!\d)(\d+)\.(\d+)(?!\d)", _dot_to_comma, s)
    return s


def extract_numbers_and_signs(text: str) -> Tuple[List[str], List[str]]:
    norm = normalize_text(_fix_ocr_initials(text))
    norm_nums = re.sub(r"-\s+(\d)", r"-\1", norm)
    nums = [m.group(1).replace(",", ".") for m in NUMBER_TOKEN_RE.finditer(norm_nums)]
    ops = [m.group(0) for m in MATH_OP_RE.finditer(norm)]
    return nums, ops


def has_negation_or_sign_conflict(q_screen: str, q_base: str) -> Tuple[bool, str]:
    q_screen_adj = _fix_leading_ocr_initial_for_base(_fix_ocr_initials(q_screen), q_base)
    q_screen_adj = _fix_ocr_cpp_code_digits(q_screen_adj, q_base)
    neg_s = extract_negations(q_screen_adj)
    neg_b = extract_negations(q_base)
    if neg_s != neg_b:
        return True, f"negation mismatch: {neg_s} vs {neg_b}"

    nums_s, ops_s = extract_numbers_and_signs(q_screen_adj)
    nums_b, ops_b = extract_numbers_and_signs(q_base)
    if Counter(nums_s) != Counter(nums_b):
        return True, f"number mismatch: {nums_s} vs {nums_b}"

    math_ops_s = [op for op in ops_s if op in {"+", "-", "^", "!=", "==", "<=", ">=", "->", "::"}]
    math_ops_b = [op for op in ops_b if op in {"+", "-", "^", "!=", "==", "<=", ">=", "->", "::"}]
    if (nums_s or nums_b or math_ops_s or math_ops_b) and Counter(math_ops_s) != Counter(math_ops_b):
        op_pat = re.compile(r"(?:(?<=\d)|(?<=\s))(\+|-|\^|!=|==|<=|>=|->|::)(?=\s|\d|$)")
        s_ops = op_pat.findall(normalize_text(q_screen_adj))
        b_ops = op_pat.findall(normalize_text(q_base))
        if Counter(s_ops) != Counter(b_ops):
            return True, f"operator mismatch: {s_ops} vs {b_ops}"

    return False, ""


def _is_long_code_ocr_noise_allowed(
    q_screen: str, base_q: str, q_score: float, matched_count: int, reason: str
) -> bool:
    if reason.startswith("negation mismatch"):
        return False
    if len(base_q) < 150 or matched_count < 2:
        return False
    q_adj = _fix_ocr_cpp_code_digits(
        _fix_leading_ocr_initial_for_base(_fix_ocr_initials(q_screen), base_q),
        base_q,
    )
    nums_s, _ = extract_numbers_and_signs(q_adj)
    nums_b, _ = extract_numbers_and_signs(base_q)
    c_s, c_b = Counter(nums_s), Counter(nums_b)

    if (
        reason.startswith("number mismatch")
        and len(base_q) >= 250
        and len(nums_b) >= 12
        and q_score >= 78.0
        and all(c_s[k] >= v for k, v in c_b.items())
    ):
        extra_nums = c_s - c_b
        if extra_nums and all(bool(re.fullmatch(r"[150]+", num)) for num in extra_nums):
            return True

    if matched_count < 3:
        return False
    if reason.startswith("operator mismatch"):
        return q_score >= 78.0
    if matched_count >= 4 and q_score >= 78.0:
        overlap_nums = sum((c_b & c_s).values())
        if overlap_nums >= max(1, len(nums_b) - 2):
            return True
    if q_score < 85.0:
        return False
    if all(c_s[k] >= v for k, v in c_b.items()):
        return True
    if len(base_q) >= 180 and len(nums_b) >= 5:
        return True
    return False


def _is_ui_noise_line(line: str) -> bool:
    s = line.strip()
    if not s:
        return True
    if UI_NAV_HEADER_RE.match(s):
        return True

    nums = re.findall(r"\d+", s)
    if len(nums) >= 5:
        rem = UI_PAGINATION_CLEAN_RE.sub("", s)
        small_nums = sum(1 for n in nums if 1 <= int(n) <= 500)
        if len(rem) <= 2 and small_nums >= 5:
            return True

    return False


def _filter_ui_noise_lines(lines: List[str]) -> List[str]:
    return [ln for ln in lines if not _is_ui_noise_line(ln)]


def _merge_multiline_options(raw_opts: List[str]) -> List[str]:
    cleaned = [_strip_option_prefix(ln) for ln in raw_opts]
    cleaned = [o for o in cleaned if o]
    if len(cleaned) <= 5:
        return cleaned

    merged: List[str] = []
    for ln in cleaned:
        if merged and MULTILINE_OPT_CONT_RE.match(ln):
            merged[-1] = f"{merged[-1]} {ln}".strip()
        else:
            merged.append(ln)
    return merged


def _find_code_block_end(lines: List[str], start_idx: int) -> int:
    """Find the last line index of a C++ code block starting at start_idx, leaving >=2 option lines."""
    depth = 0
    saw_code = False
    saw_brace = False
    last_code_i = start_idx - 1

    for i in range(start_idx, len(lines) - 2):
        ln = lines[i]
        is_code = bool(CPP_CODE_LINE_RE.search(ln))
        opens = ln.count("{")
        closes = ln.count("}")

        if saw_code and depth <= 0 and not is_code and opens == 0 and closes == 0:
            break

        if is_code or depth > 0 or opens > 0 or closes > 0:
            saw_code = True
            if opens > 0:
                saw_brace = True
            depth += opens - closes
            last_code_i = i
            if saw_brace and depth <= 0 and closes > 0:
                # Check if next line continues the same statement/code (e.g. else / while / return / another fn)
                nxt = lines[i + 1] if (i + 1) < len(lines) else ""
                if not re.match(r"^\s*(?:else\b|while\b|catch\b|return\b|cout\b|printf\b|delete\b|[A-Za-z_]\w*\s*->)", nxt):
                    break
        else:
            break

    return last_code_i


def parse_question_and_options(raw_text: str) -> Tuple[str, List[str]]:
    """
    Splits raw text (clipboard or OCR) into (question, options).
    Handles numbered/bulleted options, multi-line C++ code questions, and multi-line options.
    """
    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
    lines = _filter_ui_noise_lines(lines)
    if len(lines) < 2:
        return (lines[0] if lines else ""), []

    # 1. Closing condition line after a multi-line question/code block (e.g. "будет верным:", "определить значения ...:")
    closing_idx = -1
    for i, ln in enumerate(lines[:-2]):
        if Q_CLOSING_BOUNDARY_RE.search(ln):
            closing_idx = i
    if closing_idx != -1:
        if (
            not (lines[closing_idx].endswith(":") or lines[closing_idx].endswith("?"))
            and closing_idx + 1 < len(lines) - 2
            and (lines[closing_idx + 1].endswith(":") or lines[closing_idx + 1].endswith("?"))
        ):
            closing_idx += 1
        question = " ".join(lines[:closing_idx + 1]).strip()
        options = _merge_multiline_options(lines[closing_idx + 1:])
        if len(options) >= 2:
            return question, options

    # 2. Header prompt followed by a multi-line C++ code block (e.g. "Результат работы кода\nint main() { ... }")
    if Q_CODE_ABOVE_OPTIONS_RE.search(lines[0]) and len(lines) >= 4:
        code_end = _find_code_block_end(lines, 1)
        if code_end >= 1 and len(lines) - (code_end + 1) >= 2:
            question = " ".join(lines[:code_end + 1]).strip()
            options = _merge_multiline_options(lines[code_end + 1:])
            if len(options) >= 2:
                return question, options

    # 3. Explicitly numbered/bulleted options
    marked_indices = [i for i, ln in enumerate(lines) if OPTION_PREFIX_RE.match(ln)]
    if len(marked_indices) >= 2 and marked_indices[0] >= 1:
        first_opt = marked_indices[0]
        question = " ".join(lines[:first_opt]).strip()
        options = []
        for idx, line_i in enumerate(marked_indices):
            end_i = marked_indices[idx + 1] if idx + 1 < len(marked_indices) else len(lines)
            chunk = " ".join(lines[line_i:end_i]).strip()
            cleaned = _strip_option_prefix(chunk)
            if cleaned:
                options.append(cleaned)
        return question, options

    # 4. Standard question ending with '?' or ':' (skip if followed immediately by C++ code block)
    q_end = -1
    for i, ln in enumerate(lines[:-1]):
        if ln.endswith("?") or ln.endswith(":"):
            q_end = i
            break
    if q_end != -1 and len(lines) - (q_end + 1) >= 2:
        if CPP_CODE_LINE_RE.search(lines[q_end + 1]):
            code_end = _find_code_block_end(lines, q_end + 1)
            if code_end > q_end and len(lines) - (code_end + 1) >= 2:
                # Only treat code as part of question if lines after code are NOT all C++ declarations
                tail = lines[code_end + 1:]
                if not all(CPP_CODE_LINE_RE.search(t) for t in tail):
                    question = " ".join(lines[:code_end + 1]).strip()
                    options = _merge_multiline_options(tail)
                    if len(options) >= 2:
                        return question, options
        question = " ".join(lines[:q_end + 1]).strip()
        options = _merge_multiline_options(lines[q_end + 1:])
        return question, options

    # 5. Plain newline-separated fallback
    question = lines[0]
    options = _merge_multiline_options(lines[1:])
    return question, options


def _normalize_brace_int_array(text: str) -> str:
    s = normalize_text(text, strip_prefix=True)
    return re.sub(r"\s+", " ", re.sub(r"[{},.]", " ", s)).strip()


def match_answer_to_options(
    answer_text: str,
    visible_options: List[str],
    min_option_score: float = 82.0,
    short_max_len: int = 8
) -> Tuple[Optional[int], float]:
    """
    Finds which visible option (1-based index) matches answer_text.
    Uses strict equality for short answers / numbers / symbols,
    and order-preserving matching for numeric / array options.
    """
    ans_strict = normalize_strict(answer_text)
    ans_norm = normalize_text(answer_text, strip_prefix=True)
    if not ans_strict:
        return None, 0.0
    has_alnum = bool(re.search(r"[a-zа-я0-9]", ans_strict))
    has_letters = bool(re.search(r"[a-zа-я]", ans_strict))
    is_brace_int_array = (
        ans_norm.startswith("{")
        and not has_letters
        and bool(re.search(r"\d", ans_norm))
        and not re.search(r"\d\.\d", ans_norm)
    )
    ans_arr = _normalize_brace_int_array(answer_text) if is_brace_int_array else ""

    is_short_or_numeric = (
        not is_brace_int_array
        and (
            not has_alnum
            or len(ans_strict) <= short_max_len
            or bool(re.fullmatch(r"[+\-]?\d+(?:[.,/]\d+)?", ans_strict))
        )
    )

    is_numeric_seq = (
        not is_brace_int_array
        and bool(re.fullmatch(r"[\d.\-\s]+", ans_strict))
        and bool(re.search(r"\d", ans_strict))
    )
    ans_compact = re.sub(r"\s+", "", ans_strict) if is_numeric_seq else ""

    best_idx = None
    best_score = 0.0
    second_score = 0.0

    for idx, opt in enumerate(visible_options, start=1):
        opt_strict = normalize_strict(opt)
        opt_norm = normalize_text(opt, strip_prefix=True)

        if opt_strict == ans_strict or opt_norm == ans_norm:
            score = 100.0
        elif is_brace_int_array:
            opt_arr = _normalize_brace_int_array(opt)
            if opt_arr == ans_arr:
                score = 100.0
            else:
                score = min(96.0, fuzzy_ratio(ans_arr, opt_arr))
        elif (
            is_numeric_seq
            and re.fullmatch(r"[\d.\-\s]+", opt_strict)
            and re.sub(r"\s+", "", opt_strict) == ans_compact
        ):
            score = 99.0
        elif is_short_or_numeric:
            score = 0.0
        elif not has_letters:
            score = min(96.0, fuzzy_ratio(ans_norm, opt_norm))
        else:
            score = min(96.0, max(fuzzy_ratio(ans_norm, opt_norm), fuzzy_token_sort(ans_norm, opt_norm)))

        if score > best_score:
            second_score = best_score
            best_score = score
            best_idx = idx
        elif score > second_score:
            second_score = score

    if is_brace_int_array:
        threshold = 75.0
    elif is_short_or_numeric:
        threshold = 99.0
    else:
        threshold = min_option_score
    if best_idx is not None and best_score >= threshold:
        if second_score >= threshold and (best_score - second_score) < 3.0:
            return None, best_score
        return best_idx, best_score

    # Special OCR fallback for '~' misread as standalone '-' (only if no real '-' option conflicts)
    if ans_strict == "~":
        dash_indices = [
            idx for idx, opt in enumerate(visible_options, start=1)
            if normalize_strict(opt) == "-"
        ]
        if len(dash_indices) == 1:
            return dash_indices[0], 100.0

    return None, best_score


def _find_option_by_elimination(
    answer_text: str,
    base_opts: List[str],
    visible_options: List[str],
    min_option_score: float = 82.0,
    short_max_len: int = 8,
) -> Optional[int]:
    """If 5 base options & 5 visible options and 4 wrong options uniquely occupy 4 slots, return the 5th slot."""
    if len(base_opts) != 5 or len(visible_options) != 5:
        return None
    ans_strict = normalize_strict(answer_text)
    ans_norm = normalize_text(answer_text, strip_prefix=True)
    wrong_base = [
        bo for bo in base_opts
        if normalize_strict(bo) != ans_strict and normalize_text(bo, strip_prefix=True) != ans_norm
    ]
    if len(wrong_base) != 4:
        return None
    occupied = set()
    for wbo in wrong_base:
        idx_w, _ = match_answer_to_options(wbo, visible_options, min_option_score, short_max_len)
        if idx_w is None:
            return None
        occupied.add(idx_w)
    if len(occupied) == 4:
        return ({1, 2, 3, 4, 5} - occupied).pop()
    return None


class BookIndex:
    """Lightweight offline BM25 index over TXT / MD / PDF / DOCX files."""

    def __init__(self, books_dir: Path):
        self.books_dir = books_dir
        self.chunks: List[Dict[str, str]] = []
        self.tokenized: List[List[str]] = []
        self.bm25 = None

    @staticmethod
    def _tokenize(text: str) -> List[str]:
        return re.findall(r"[a-zа-я0-9]{2,}", normalize_text(text))

    @staticmethod
    def _chunk_text(text: str, source_name: str, chunk_size: int = 650, overlap: int = 120) -> List[Dict[str, str]]:
        raw_paras = [re.sub(r"\s+", " ", p).strip() for p in re.split(r"\r?\n\s*\r?\n", text)]
        raw_paras = [p for p in raw_paras if p]
        if not raw_paras:
            return []

        out: List[Dict[str, str]] = []
        for para in raw_paras:
            if len(para) <= chunk_size:
                out.append({"source": source_name, "text": para})
                continue
            start = 0
            while start < len(para):
                end = min(len(para), start + chunk_size)
                if end < len(para):
                    space_pos = para.rfind(" ", start + chunk_size // 2, end)
                    if space_pos != -1:
                        end = space_pos
                piece = para[start:end].strip()
                if piece:
                    out.append({"source": source_name, "text": piece})
                if end >= len(para):
                    break
                start = max(end - overlap, start + 1)
                if start < len(para) and para[start - 1] != " ":
                    next_space = para.find(" ", start)
                    if next_space != -1 and next_space < end:
                        start = next_space + 1
        return out

    def load(self) -> int:
        self.chunks.clear()
        self.tokenized.clear()
        self.bm25 = None

        if not self.books_dir.exists():
            return 0

        for path in sorted(self.books_dir.rglob("*")):
            if not path.is_file():
                continue
            ext = path.suffix.lower()
            text = ""
            try:
                if ext in {".txt", ".md"}:
                    text = path.read_text(encoding="utf-8", errors="ignore")
                elif ext == ".pdf" and fitz is not None:
                    doc = fitz.open(str(path))
                    text = "\n".join(page.get_text("text") for page in doc)
                    doc.close()
                elif ext == ".docx" and docx is not None:
                    d = docx.Document(str(path))
                    text = "\n".join(p.text for p in d.paragraphs if p.text.strip())
            except Exception as e:
                logger.warning("Failed to read book %s: %s", path.name, e)
                continue

            for ch in self._chunk_text(text, path.name):
                toks = self._tokenize(ch["text"])
                if toks:
                    self.chunks.append(ch)
                    self.tokenized.append(toks)

        if self.tokenized and BM25Okapi is not None:
            self.bm25 = BM25Okapi(self.tokenized)
        return len(self.chunks)

    def search(self, query: str, top_k: int = 4) -> List[Dict[str, str]]:
        if not self.chunks:
            return []
        q_toks = self._tokenize(query)
        if not q_toks:
            return []

        if self.bm25 is not None:
            scores = self.bm25.get_scores(q_toks)
            ranked = sorted(enumerate(scores), key=lambda x: x[1], reverse=True)
            return [self.chunks[i] for i, sc in ranked[:top_k] if sc > 0]

        q_set = set(q_toks)
        scored = []
        for idx, toks in enumerate(self.tokenized):
            overlap = len(q_set.intersection(toks))
            if overlap > 0:
                scored.append((idx, overlap / (len(q_set) + 1e-6)))
        scored.sort(key=lambda x: x[1], reverse=True)
        return [self.chunks[i] for i, _ in scored[:top_k]]


class LocalLLMClient:
    """Zero-dependency OpenAI-compatible HTTP client for llama-server.exe."""

    def __init__(self, host: str = "127.0.0.1", port: int = 8080, timeout_sec: int = 90):
        self.base_url = f"http://{host}:{port}"
        self.timeout_sec = timeout_sec
        self.last_health_error: str = ""

    def is_healthy(self) -> bool:
        try:
            req = urllib.request.Request(f"{self.base_url}/health", method="GET")
            with LOCAL_OPENER.open(req, timeout=2) as resp:
                self.last_health_error = ""
                return resp.status == 200
        except urllib.error.HTTPError as e:
            self.last_health_error = f"HTTP {e.code}: {e.reason}"
            return False
        except Exception as e:
            self.last_health_error = f"{type(e).__name__}: {e}"
            return False

    def chat_json(self, system_prompt: str, user_prompt: str, temperature: float = 0.0) -> Optional[Dict[str, Any]]:
        payload = {
            "model": "local",
            "temperature": temperature,
            "max_tokens": 350,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
        }
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            f"{self.base_url}/v1/chat/completions",
            data=data,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with LOCAL_OPENER.open(req, timeout=self.timeout_sec) as resp:
                body = json.loads(resp.read().decode("utf-8"))
            content = body["choices"][0]["message"]["content"]
            return extract_json_object(content)
        except Exception as e:
            logger.warning("LLM request failed: %s", e)
            return None


def extract_json_object(text: str) -> Optional[Dict[str, Any]]:
    if not text:
        return None
    cleaned = re.sub(r"<think>.*?</think>", "", text, flags=re.DOTALL).strip()
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start == -1 or end == -1 or end <= start:
        return None
    try:
        return json.loads(cleaned[start:end + 1])
    except json.JSONDecodeError:
        return None


def verify_quote_in_passages(quote: str, passages: List[Dict[str, str]], min_len: int = 12) -> bool:
    q_norm = normalize_text(quote)
    if len(q_norm) < min_len:
        return False
    for p in passages:
        p_norm = normalize_text(p["text"])
        if q_norm in p_norm:
            return True
        if fuzzy_partial(q_norm, p_norm) >= 90.0:
            return True
    return False


class QAEngine:
    def __init__(
        self,
        qa_items: List[Dict[str, Any]],
        book_index: Optional[BookIndex] = None,
        llm_client: Optional[Any] = None,
        config: Optional[Dict[str, Any]] = None,
    ):
        self.qa_items = qa_items
        self.book_index = book_index
        self.llm_client = llm_client
        self.cfg = (config or {}).get("matching", {})

    def analyze_raw_text(self, raw_text: str) -> EngineResult:
        min_chars = int(self.cfg.get("min_ocr_chars", 15))
        if not raw_text or len(normalize_text(raw_text)) < min_chars:
            return EngineResult("doubt", "?", reason_code="т", debug_info="too little text")

        question, options = parse_question_and_options(raw_text)
        if not question or len(options) < 2:
            fb = self._check_qa_base_fulltext(raw_text)
            if fb is not None:
                return fb
            return EngineResult("doubt", "?", reason_code="т", debug_info="could not parse question+options")

        res = self._solve_with_fulltext_fallback(question, options, raw_text)
        return res

    def _clean_question_and_options(self, question: str, visible_options: List[str]) -> Tuple[str, List[str]]:
        q_clean = _fix_ocr_initials(_fix_latin_homoglyphs(question))
        cleaned_options: List[str] = []
        for opt in visible_options:
            fixed = _fix_latin_homoglyphs(opt).strip()
            stripped = _strip_option_prefix(fixed)
            cleaned_options.append(stripped or fixed)
        return q_clean, cleaned_options

    def _solve_with_fulltext_fallback(
        self, question: str, visible_options: List[str], raw_text: str
    ) -> EngineResult:
        q_clean, cleaned_options = self._clean_question_and_options(question, visible_options)
        l1 = self._check_qa_base(q_clean, cleaned_options)
        if l1 is not None and l1.status == "ok" and l1.option_index is not None:
            return l1

        if l1 is None or l1.reason_code == "н" or (l1.status == "ok" and l1.option_index is None):
            fb = self._check_qa_base_fulltext(raw_text)
            if fb is not None and (l1 is None or fb.option_index is not None or l1.status != "ok"):
                return fb

        if l1 is not None:
            return l1

        if self.llm_client is None:
            return EngineResult("doubt", "?", reason_code="", debug_info="not in base, LLM offline")

        l2 = self._check_books_rag(q_clean, cleaned_options)
        if l2 is not None:
            return l2

        return self._check_llm_two_pass(q_clean, cleaned_options)

    def solve(self, question: str, visible_options: List[str]) -> EngineResult:
        q_clean, cleaned_options = self._clean_question_and_options(question, visible_options)

        l1 = self._check_qa_base(q_clean, cleaned_options)
        if l1 is not None:
            return l1

        if self.llm_client is None:
            return EngineResult("doubt", "?", reason_code="", debug_info="not in base, LLM offline")

        l2 = self._check_books_rag(q_clean, cleaned_options)
        if l2 is not None:
            return l2

        return self._check_llm_two_pass(q_clean, cleaned_options)

    def _check_qa_base_fulltext(self, raw_text: str) -> Optional[EngineResult]:
        if not self.qa_items:
            return None

        lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
        lines = _filter_ui_noise_lines(lines)
        if len(lines) < 3:
            return None

        min_opt = float(self.cfg.get("qa_min_option_score", 82))
        margin_gap = float(self.cfg.get("qa_margin_gap", 6))
        short_len = int(self.cfg.get("short_answer_max_len", 8))

        full_fixed = _fix_ocr_initials(_fix_latin_homoglyphs(" ".join(lines)))
        full_norm = normalize_text(full_fixed)
        full_toks = set(re.findall(r"[a-zа-я0-9_]{2,}", full_norm))

        prelim = []
        for item in self.qa_items:
            base_opts = item.get("options") or []
            if len(base_opts) < 3:
                continue
            base_q = item.get("question", "")
            base_q_norm = normalize_text(base_q)
            if not base_q_norm:
                continue
            q_toks = set(re.findall(r"[a-zа-я0-9_]{2,}", base_q_norm))
            tok_cov = (len(q_toks.intersection(full_toks)) / max(1, len(q_toks))) * 100.0
            part = fuzzy_partial(base_q_norm, full_norm)
            q_hit = max(part, tok_cov)
            if q_hit >= 72.0:
                prelim.append((q_hit, item))

        if not prelim:
            return None

        prelim.sort(key=lambda x: x[0], reverse=True)
        best_hit = prelim[0][0]
        candidates = [p for p in prelim if p[0] >= max(72.0, best_hit - 15.0)][:25]

        valid_matches = []
        passed_fulltext = []
        had_strong_missing = False

        for q_hit, item in candidates:
            base_q = item.get("question", "")
            base_opts = item.get("options") or []
            ans = item.get("answer", "")

            best_split = None
            best_opt_hits = 0
            start_i = max(1, len(lines) - 10)
            for split_i in range(start_i, len(lines) - 1):
                tail_opts = _merge_multiline_options(
                    [_fix_latin_homoglyphs(ln) for ln in lines[split_i:]]
                )
                if len(tail_opts) < 2 or len(tail_opts) > 8:
                    continue
                hits = 0
                for bo in base_opts:
                    idx_o, _ = match_answer_to_options(bo, tail_opts, min_opt, short_len)
                    if idx_o is not None:
                        hits += 1
                if hits > best_opt_hits or (hits == best_opt_hits and best_split is not None and abs(len(tail_opts) - len(base_opts)) < abs(len(best_split[1]) - len(base_opts))):
                    best_opt_hits = hits
                    best_split = (split_i, tail_opts)

            if best_split is None or best_opt_hits < 3:
                continue

            split_i, tail_opts = best_split
            q_part = _fix_ocr_initials(_fix_latin_homoglyphs(" ".join(lines[:split_i])))
            conflict, reason = has_negation_or_sign_conflict(q_part, base_q)
            if conflict and not _is_long_code_ocr_noise_allowed(q_part, base_q, q_hit, best_opt_hits, reason):
                continue

            passed_fulltext.append((q_hit, item, best_opt_hits))
            opt_idx, _ = match_answer_to_options(ans, tail_opts, min_opt, short_len)
            opt_display = tail_opts[opt_idx - 1] if opt_idx is not None else ""
            if opt_idx is None:
                elim_idx = _find_option_by_elimination(ans, base_opts, tail_opts, min_opt, short_len)
                if elim_idx is not None:
                    opt_idx = elim_idx
                    opt_display = str(ans).strip()
                    logger.info(
                        "Fulltext option found by elimination (slot=%d, opts=%d/%d): %s",
                        opt_idx, best_opt_hits, len(base_opts), opt_display,
                    )
            if opt_idx is None:
                if q_hit >= 85.0:
                    had_strong_missing = True
                continue

            overlap_bonus = (best_opt_hits / max(1, len(base_opts))) * 20.0
            total_score = q_hit + overlap_bonus
            valid_matches.append((total_score, q_hit, opt_idx, opt_display, best_opt_hits, len(base_opts)))

        if valid_matches:
            valid_matches.sort(key=lambda x: x[0], reverse=True)
            best = valid_matches[0]
            for other in valid_matches[1:]:
                if other[2] != best[2] and (best[0] - other[0]) < margin_gap:
                    return EngineResult("doubt", "?", reason_code="д", debug_info="two close fulltext QA candidates")
            return EngineResult(
                status="ok",
                source="b",
                option_index=best[2],
                option_text=best[3],
                debug_info=f"fulltext base score={best[1]:.1f} opts={best[4]}/{best[5]}",
            )

        if had_strong_missing:
            strong_ft = [(sc, it, mc) for sc, it, mc in passed_fulltext if sc >= 85.0 and mc >= 3]
            if len(strong_ft) == 1:
                top_hit, top_item, top_mc = strong_ft[0]
                ans_text = str(top_item.get("answer", "")).strip()
                if ans_text:
                    return EngineResult(
                        status="ok",
                        source="b",
                        option_index=None,
                        option_text=ans_text,
                        debug_info=f"single fulltext survivor without slot (score={top_hit:.1f}, opts={top_mc})",
                    )
            if len(passed_fulltext) == 1:
                top_hit, top_item, _ = passed_fulltext[0]
                has_close_header = any(
                    other is not top_item and sc >= top_hit - 10.0
                    for sc, other in prelim
                )
                ans_text = str(top_item.get("answer", "")).strip()
                if top_hit >= 92.0 and not has_close_header and ans_text:
                    return EngineResult(
                        status="ok",
                        source="b",
                        option_index=None,
                        option_text=ans_text,
                        debug_info=f"unique fulltext base answer without slot (score={top_hit:.1f})",
                    )
            return EngineResult("doubt", "?", reason_code="н", debug_info="fulltext matched base+options, answer index unclear")
        return None

    def _check_qa_base(self, question: str, visible_options: List[str]) -> Optional[EngineResult]:
        if not self.qa_items:
            return None

        min_q = float(self.cfg.get("qa_min_question_score", 78))
        min_opt = float(self.cfg.get("qa_min_option_score", 82))
        margin_gap = float(self.cfg.get("qa_margin_gap", 6))
        short_len = int(self.cfg.get("short_answer_max_len", 8))

        q_norm = normalize_text(question)
        scored_items = []
        for item in self.qa_items:
            base_q = item.get("question", "")
            base_q_norm = normalize_text(base_q)
            q_score = max(fuzzy_ratio(q_norm, base_q_norm), fuzzy_token_sort(q_norm, base_q_norm))
            if q_score >= min_q - 10:
                scored_items.append((q_score, item))

        scored_items.sort(key=lambda x: x[0], reverse=True)
        if not scored_items:
            return None
        best_q_score = scored_items[0][0]
        top_candidates = [
            pair for pair in scored_items
            if pair[0] >= min_q and pair[0] >= best_q_score - 12.0
        ]
        if not top_candidates:
            top_candidates = scored_items[:5]

        had_sign_conflict = False
        had_missing_option = False
        valid_matches = []
        passed_guard = []

        for q_score, item in top_candidates:
            if q_score < min_q:
                continue

            base_q = item.get("question", "")
            base_opts = item.get("options") or []
            matched_count = 0
            overlap_bonus = 0.0
            if base_opts:
                for bo in base_opts:
                    idx_o, _ = match_answer_to_options(bo, visible_options, min_opt, short_len)
                    if idx_o is not None:
                        matched_count += 1
                overlap_bonus = (matched_count / max(1, len(base_opts))) * 15.0

            conflict, reason = has_negation_or_sign_conflict(question, base_q)
            if conflict:
                if _is_long_code_ocr_noise_allowed(question, base_q, q_score, matched_count, reason):
                    logger.info(
                        "Allowing long-code OCR noise (score=%.1f, opts=%d/%d, %s)",
                        q_score, matched_count, len(base_opts), reason,
                    )
                else:
                    had_sign_conflict = True
                    logger.info("Candidate rejected (%s): %s", reason, base_q)
                    continue

            passed_guard.append((q_score, item, matched_count))
            ans = item.get("answer", "")
            opt_idx, opt_score = match_answer_to_options(ans, visible_options, min_opt, short_len)
            opt_display = visible_options[opt_idx - 1] if opt_idx is not None else ""
            if opt_idx is None:
                elim_idx = _find_option_by_elimination(ans, base_opts, visible_options, min_opt, short_len)
                if elim_idx is not None:
                    opt_idx = elim_idx
                    opt_display = str(ans).strip()
                    logger.info(
                        "Option found by elimination (slot=%d, score=%.1f, opts=%d/%d): %s",
                        opt_idx, q_score, matched_count, len(base_opts), opt_display,
                    )
            if opt_idx is None:
                if q_score >= 85.0:
                    had_missing_option = True
                continue

            total_score = q_score + overlap_bonus
            valid_matches.append((total_score, q_score, opt_idx, opt_display))

        if valid_matches:
            valid_matches.sort(key=lambda x: x[0], reverse=True)
            best = valid_matches[0]
            for other in valid_matches[1:]:
                if other[2] != best[2] and (best[0] - other[0]) < margin_gap:
                    return EngineResult("doubt", "?", reason_code="д", debug_info="two close QA candidates")
            return EngineResult(
                status="ok",
                source="b",
                option_index=best[2],
                option_text=best[3],
                debug_info=f"base score={best[1]:.1f}",
            )

        if had_missing_option:
            strong_survivors = [(sc, it, mc) for sc, it, mc in passed_guard if sc >= 85.0 and mc >= 3]
            if len(strong_survivors) == 1:
                top_score, top_item, top_mc = strong_survivors[0]
                ans_text = str(top_item.get("answer", "")).strip()
                if ans_text:
                    return EngineResult(
                        status="ok",
                        source="b",
                        option_index=None,
                        option_text=ans_text,
                        debug_info=f"single survivor without slot (score={top_score:.1f}, opts={top_mc})",
                    )
            if len(passed_guard) == 1:
                top_score, top_item, _ = passed_guard[0]
                has_close_header = any(
                    other is not top_item and sc >= top_score - 10.0
                    for sc, other in scored_items
                )
                ans_text = str(top_item.get("answer", "")).strip()
                if top_score >= 92.0 and not has_close_header and ans_text:
                    return EngineResult(
                        status="ok",
                        source="b",
                        option_index=None,
                        option_text=ans_text,
                        debug_info=f"unique base answer without slot (score={top_score:.1f})",
                    )
            return EngineResult("doubt", "?", reason_code="н", debug_info="question found in base, answer not on screen")
        if had_sign_conflict:
            return EngineResult("doubt", "?", reason_code="з", debug_info="negation/sign/number mismatch with base")
        return None

    def _check_books_rag(self, question: str, visible_options: List[str]) -> Optional[EngineResult]:
        if self.book_index is None or not self.book_index.chunks:
            return None

        top_k = int(self.cfg.get("rag_top_k", 4))
        query = question + " " + " ".join(visible_options)
        passages = self.book_index.search(query, top_k=top_k)
        if not passages:
            return None

        passages_block = "\n\n".join(
            f"[{i}] ({p['source']}): {p['text']}" for i, p in enumerate(passages, start=1)
        )
        opts_block = "\n".join(f"{i}. {opt}" for i, opt in enumerate(visible_options, start=1))

        sys_prompt = (
            "Ты строгий проверяющий. Отвечай ТОЛЬКО на основе приведённых фрагментов текста. "
            "Верни строго один JSON-объект без лишнего текста: "
            '{"option_index": <целое число от 1 до N или null>, "quote": "<дословная цитата из фрагмента не короче 15 символов>", "confident": true/false}. '
            "Если в фрагментах нет прямого ответа, верни confident: false и option_index: null."
        )
        user_prompt = (
            f"Фрагменты из конспектов:\n{passages_block}\n\n"
            f"Вопрос: {question}\n\n"
            f"Варианты ответа:\n{opts_block}\n\n"
            "Выбери точный номер варианта и приведи дословную цитату из фрагмента."
        )

        resp = self.llm_client.chat_json(sys_prompt, user_prompt, temperature=0.0)
        if not resp or not resp.get("confident"):
            return None

        idx = resp.get("option_index")
        quote = str(resp.get("quote") or "")
        if not isinstance(idx, int) or not (1 <= idx <= len(visible_options)):
            return None

        if not verify_quote_in_passages(quote, passages):
            logger.info("RAG quote verification failed: %r", quote)
            return None

        return EngineResult(
            status="ok",
            source="k",
            option_index=idx,
            option_text=visible_options[idx - 1],
            debug_info="verified RAG quote",
        )

    def _check_llm_two_pass(self, question: str, visible_options: List[str]) -> EngineResult:
        opts_block = "\n".join(f"{i}. {opt}" for i, opt in enumerate(visible_options, start=1))

        sys1 = (
            "Ты внимательный эксперт. Разбери каждый вариант ответа по очереди, следи за частицами 'не', "
            "знаками и точными формулировками. Верни строго JSON: "
            '{"option_index": <1..N или null>, "reasoning": "<кратко>", "confident": true/false}.'
        )
        usr1 = f"Вопрос: {question}\n\nВарианты:\n{opts_block}"
        r1 = self.llm_client.chat_json(sys1, usr1, temperature=0.0)
        if not r1 or not r1.get("confident"):
            return EngineResult("doubt", "?", reason_code="р", debug_info="LLM pass 1 not confident")

        idx1 = r1.get("option_index")
        if not isinstance(idx1, int) or not (1 <= idx1 <= len(visible_options)):
            return EngineResult("doubt", "?", reason_code="р", debug_info="LLM pass 1 invalid index")

        sys2 = (
            "Ты строгий критик. Попробуй ОПРОВЕРГНУТЬ выбранный вариант. Проверь частицы 'не'/'кроме', "
            "знаки +/-, синтаксис кода и формулировки. Верни строго JSON: "
            '{"agrees": true/false, "option_index": <1..N или null>, "confident": true/false}.'
        )
        usr2 = (
            f"Вопрос: {question}\n\nВарианты:\n{opts_block}\n\n"
            f"Предварительный выбор: вариант {idx1} ({visible_options[idx1 - 1]}).\n"
            f"Обоснование: {r1.get('reasoning', '')}\n\n"
            "Проверь, нет ли подвоха или ошибки."
        )
        r2 = self.llm_client.chat_json(sys2, usr2, temperature=0.0)
        if not r2 or not r2.get("confident") or not r2.get("agrees"):
            return EngineResult("doubt", "?", reason_code="р", debug_info="LLM critic rejected pass 1")

        idx2 = r2.get("option_index")
        if idx2 != idx1:
            return EngineResult("doubt", "?", reason_code="р", debug_info=f"LLM conflict: {idx1} vs {idx2}")

        return EngineResult(
            status="ok",
            source="i",
            option_index=idx1,
            option_text=visible_options[idx1 - 1],
            debug_info="LLM two-pass agreed",
        )
