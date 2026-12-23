# -*- coding: utf-8 -*-
"""
Utility to convert a plain TXT file into data/qa.json.

Supported TXT formats:
1) Question + 1 correct answer:
   Q: Какая функция вычисляет длину строки в Python?
   A: len()

2) Question + all options (mark correct option with *):
   Q: Какая структура данных изменяемая?
   * list
   - tuple
   - str
   - int

Usage:
   py\python.exe app\convert_qa.py my_questions.txt
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
OUT_PATH = ROOT_DIR / "data" / "qa.json"


def parse_txt(text: str):
    items = []
    cur_q = None
    cur_ans = None
    cur_opts = []

    def flush():
        nonlocal cur_q, cur_ans, cur_opts
        if cur_q and cur_ans:
            entry = {"question": cur_q.strip(), "answer": cur_ans.strip()}
            if cur_opts:
                entry["options"] = [o.strip() for o in cur_opts]
            items.append(entry)
        cur_q, cur_ans, cur_opts = None, None, []

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            flush()
            continue
        if line.startswith("Q:") or line.startswith("В:"):
            flush()
            cur_q = line[2:].strip()
        elif line.startswith("A:") or line.startswith("О:"):
            cur_ans = line[2:].strip()
        elif line.startswith("*"):
            val = line[1:].strip()
            cur_ans = val
            cur_opts.append(val)
        elif line.startswith("-"):
            cur_opts.append(line[1:].strip())
        elif cur_q and cur_ans is None and not cur_opts:
            cur_q += " " + line

    flush()
    return items


def main():
    if len(sys.argv) < 2:
        print("Usage: python app\\convert_qa.py <input.txt> [output.json]")
        sys.exit(1)

    in_path = Path(sys.argv[1])
    out_path = Path(sys.argv[2]) if len(sys.argv) >= 3 else OUT_PATH
    items = parse_txt(in_path.read_text(encoding="utf-8"))

    seen = set()
    dups = 0
    shorts = 0
    for it in items:
        key = it["question"].lower()
        if key in seen:
            dups += 1
        seen.add(key)
        if len(it["answer"]) <= 4:
            shorts += 1

    out_path.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Saved {len(items)} items -> {out_path}")
    if dups:
        print(f"Warning: {dups} duplicate question(s) detected.")
    if shorts:
        print(f"Note: {shorts} very short answer(s) (<=4 chars) — strict matching will apply automatically.")


if __name__ == "__main__":
    main()
