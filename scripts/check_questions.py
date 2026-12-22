#!/usr/bin/env python3
"""Four-Reason Check for an SPLE-style question sheet (.xlsx). Explain all four, recall none.
Created by Mohamed Abdel-Daim. Usage: check_questions.py FILE [--sample]"""
import re, sys
from openpyxl import load_workbook

COLS = ["stem", "A", "B", "C", "D", "answer", "explain_correct",
        "why_A", "why_B", "why_C", "why_D", "reference"]

def load(path):
    rows = load_workbook(path, data_only=True).active.iter_rows(values_only=True)
    head = [str(h).strip() for h in next(rows)]
    missing = [c for c in COLS if c not in head]
    if missing:
        sys.exit("Missing columns: " + ", ".join(missing))
    out = []
    for r in rows:
        if any(r):
            d = dict(zip(head, ["" if v is None else str(v).strip() for v in r]))
            d["answer"] = d["answer"].upper()
            out.append(d)
    return out

def check(qs, sample=False):
    errors, seen = [], {}
    if not sample and len(qs) != 30:
        errors.append(f"Set has {len(qs)} questions; the pattern needs 30 (15 + 15).")
    for n, q in enumerate(qs, 1):
        e = lambda m: errors.append(f"Q{n}: {m}")
        words = len(q["stem"].split())
        if not 14 <= words <= 24: e(f"stem has {words} words (14-24)")
        if not q["stem"].endswith("?"): e("stem must end with a question mark")
        if re.search(r"\b(not|except|least|false|incorrect)\b", q["stem"], re.I):
            e("negative stem")
        opts = [q[k] for k in "ABCD"]
        if not all(opts): e("needs four options"); continue
        if len({o.lower() for o in opts}) < 4: e("repeated option")
        if re.search(r"\b(all|none) of the above\b", " ".join(opts), re.I):
            e("'all/none of the above'")
        wc = [len(o.split()) for o in opts]
        if max(wc) / min(wc) > 1.20: e(f"option word-count ratio {max(wc)/min(wc):.2f} > 1.20")
        if q["answer"] not in ("A", "B", "C", "D"): e("answer must be A-D"); continue
        i = "ABCD".index(q["answer"])
        if all(len(opts[i]) > len(o) for j, o in enumerate(opts) if j != i):
            e("correct option is the longest")
        if not q["explain_correct"]: e("missing explanation")
        for k in "ABCD":
            if k != q["answer"] and not q[f"why_{k}"]: e(f"missing why_{k}")
        if not q["reference"]: e("missing reference")
        key = re.sub(r"\W+", " ", q["stem"].lower()).strip()
        if key in seen: e(f"duplicate of Q{seen[key]}")
        seen[key] = n
    keys = [q["answer"] for q in qs]
    for i in range(len(keys) - 2):
        if keys[i] == keys[i+1] == keys[i+2]:
            errors.append(f"Q{i+1}-Q{i+3}: same answer letter three times in a row")
    if not sample and len(keys) == 30:
        for k in "ABCD":
            if not 6 <= keys.count(k) <= 9:
                errors.append(f"Answer {k} used {keys.count(k)} times (aim for 7-8)")
    return errors

if __name__ == "__main__":
    qs = load(sys.argv[1])
    errs = check(qs, "--sample" in sys.argv)
    print("\n".join(errs) if errs else f"Four-Reason Check OK: {len(qs)} questions passed.")
    sys.exit(1 if errs else 0)
