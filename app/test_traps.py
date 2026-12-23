# -*- coding: utf-8 -*-
"""Offline unit tests for trap cases (negations, signs, short answers, RAG quotes, LLM critique)."""

from __future__ import annotations

import json
import sys
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent
sys.path.insert(0, str(APP_DIR))

from engine import BookIndex, QAEngine


class FakeLLM:
    def __init__(self, responses):
        self.responses = list(responses)

    def chat_json(self, system_prompt, user_prompt, temperature=0.0):
        if not self.responses:
            return None
        return self.responses.pop(0)


def run_tests():
    qa_items = json.loads((ROOT_DIR / "data" / "qa.json").read_text(encoding="utf-8"))
    cfg = json.loads((APP_DIR / "config.json").read_text(encoding="utf-8"))
    book_index = BookIndex(ROOT_DIR / "data" / "books")
    book_index.load()

    engine_no_llm = QAEngine(qa_items, book_index, None, cfg)

    # 1. Shuffled options from qa.json
    res = engine_no_llm.analyze_raw_text(
        "Какая встроенная функция возвращает длину строки в Python?\n"
        "1. count()\n"
        "2. size()\n"
        "3. len()\n"
        "4. length()"
    )
    assert res.format_overlay("micro") == "3б", f"Expected 3б, got {res.format_overlay('micro')} ({res})"

    # 2. Negation flip with matching entry in base
    res_neg = engine_no_llm.analyze_raw_text(
        "Какая структура данных в Python НЕ является изменяемой?\n"
        "A) dict\n"
        "B) tuple\n"
        "C) list\n"
        "D) set"
    )
    assert res_neg.format_overlay("micro") == "2б", f"Expected 2б, got {res_neg.format_overlay('micro')} ({res_neg})"

    # 3. Pure negation trap when negated question is NOT in base -> must flag ?з
    only_pos_engine = QAEngine([qa_items[1]], None, None, cfg)
    res_trap = only_pos_engine.analyze_raw_text(
        "Какая структура данных в Python НЕ является изменяемой?\n"
        "1. list\n"
        "2. tuple\n"
        "3. str\n"
        "4. int"
    )
    assert res_trap.format_overlay("micro") == "?з", f"Expected ?з, got {res_trap.format_overlay('micro')} ({res_trap})"

    # 4. Sign / number trap: 2 - 7 = -5 vs 2 + 3 = 5
    res_minus = engine_no_llm.analyze_raw_text(
        "Чему равно значение выражения 2 - 7?\n"
        "1. 5\n"
        "2. -5\n"
        "3. 9\n"
        "4. -9"
    )
    assert res_minus.format_overlay("micro") == "2б", f"Expected 2б, got {res_minus.format_overlay('micro')} ({res_minus})"

    # 5. Short numeric answer (0 vs 1)
    res_zero = engine_no_llm.analyze_raw_text(
        "Какой код возврата функции main() в C++ обычно означает успешное завершение программы?\n"
        "1. 1\n"
        "2. -1\n"
        "3. 255\n"
        "4. 0"
    )
    assert res_zero.format_overlay("micro") == "4б", f"Expected 4б, got {res_zero.format_overlay('micro')} ({res_zero})"

    # 6. Missing answer on screen -> ?н
    res_missing = engine_no_llm.analyze_raw_text(
        "Кто является основателем психоанализа?\n"
        "1. Карл Юнг\n"
        "2. Иван Павлов\n"
        "3. Абрахам Маслоу\n"
        "4. Эрих Фромм"
    )
    assert res_missing.format_overlay("micro") == "?н", f"Expected ?н, got {res_missing.format_overlay('micro')} ({res_missing})"

    # 7. RAG with VERIFIED real quote -> 2к
    fake_rag_ok = FakeLLM([
        {
            "option_index": 2,
            "quote": "понятие ввел Леон Фестингер в 1957 году",
            "confident": True
        }
    ])
    eng_rag = QAEngine(qa_items, book_index, fake_rag_ok, cfg)
    res_rag = eng_rag.analyze_raw_text(
        "Кто ввёл понятие когнитивного диссонанса в психологии?\n"
        "1. Карл Роджерс\n"
        "2. Леон Фестингер\n"
        "3. Зигмунд Фрейд\n"
        "4. Альфред Адлер"
    )
    assert res_rag.format_overlay("micro") == "2к", f"Expected 2к, got {res_rag.format_overlay('micro')} ({res_rag})"

    # 8. RAG with HALLUCINATED quote -> rejected, falls through to LLM where critic disagrees -> ?р
    fake_rag_hallucinated = FakeLLM([
        {"option_index": 1, "quote": "это полностью выдуманная цитата которой нет в файле", "confident": True},
        {"option_index": 1, "reasoning": "возможно 1", "confident": True},
        {"agrees": False, "option_index": 2, "confident": True},
    ])
    eng_hall = QAEngine(qa_items, book_index, fake_rag_hallucinated, cfg)
    res_hall = eng_hall.analyze_raw_text(
        "Кто ввёл понятие когнитивного диссонанса в психологии?\n"
        "1. Карл Роджерс\n"
        "2. Леон Фестингер\n"
        "3. Зигмунд Фрейд\n"
        "4. Альфред Адлер"
    )
    assert res_hall.format_overlay("micro") == "?р", f"Expected ?р, got {res_hall.format_overlay('micro')} ({res_hall})"

    # 9. LLM two-pass agreement -> 3и
    fake_llm_ok = FakeLLM([
        {"option_index": 3, "reasoning": "очевидно 3", "confident": True},
        {"agrees": True, "option_index": 3, "confident": True},
    ])
    eng_llm = QAEngine([], None, fake_llm_ok, cfg)
    res_llm = eng_llm.analyze_raw_text(
        "Сколько бит в одном байте?\n"
        "1. 4\n"
        "2. 16\n"
        "3. 8\n"
        "4. 32"
    )
    assert res_llm.format_overlay("micro") == "3и", f"Expected 3и, got {res_llm.format_overlay('micro')} ({res_llm})"

    # 10. Poor OCR text -> ?т
    res_bad = engine_no_llm.analyze_raw_text("ab 12")
    assert res_bad.format_overlay("micro") == "?т", f"Expected ?т, got {res_bad.format_overlay('micro')} ({res_bad})"

    print("ALL 10 TRAP TESTS PASSED SUCCESSFULLY!")


if __name__ == "__main__":
    run_tests()
