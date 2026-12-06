#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""校验词表 CSV 与源文本 txt 是否对得上（正向 + 反向）。

正向：CSV 每一行的单词、释义首片段，必须能在 txt 里找到 → 防编造/错字
反向：txt 里每个带音标的词条行，必须被 CSV 收录 → 防漏词

用法：
    python check_csv.py 词表.csv --txt Unit2_Reading_p73-76.txt Unit2_Listening_p84.txt

退出码非 0 表示有需要修的问题。
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import Counter
from pathlib import Path

HEAD_PAT = re.compile(r"^\s*(△\s*)?([A-Za-z][A-Za-z .'&/-]*?)\s+/")


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.reader(f) if any(c.strip() for c in r)]
    if rows and rows[0] and rows[0][0].strip() in ("单词", "词组", "word"):
        rows = rows[1:]
    return rows


def main():
    ap = argparse.ArgumentParser(description="校验词表 CSV 与源文本")
    ap.add_argument("csv_path")
    ap.add_argument("--txt", nargs="+", required=True, help="源文本，可多个")
    args = ap.parse_args()

    rows = read_csv(args.csv_path)
    raw = "\n".join(Path(t).read_text(encoding="utf-8") for t in args.txt)
    # 页分隔标记不属于正文：释义常跨页断开（如「（通常指按」+「周领的）工资」），
    # 若把 ####/---- 一起拼进 flat，跨页释义会永远匹配不上。
    flat = "".join(ln for ln in raw.splitlines()
                   if not ln.startswith(("####", "----")))
    flat = flat.replace(" ", "")

    problems = []

    # 字段完整性
    empty_word = [i for i, r in enumerate(rows, 1) if not r or not r[0].strip()]
    empty_mean = [i for i, r in enumerate(rows, 1) if len(r) < 3 or not r[2].strip()]
    if empty_word:
        problems.append(f"空单词行：{empty_word[:10]}")
    if empty_mean:
        problems.append(f"空释义行：{empty_mean[:10]}")

    # 正向
    miss_word, miss_mean = [], []
    for r in rows:
        if not r or not r[0].strip():
            continue
        word = r[0].strip()
        if word.replace(" ", "") not in flat:
            miss_word.append(word)
        if len(r) >= 3 and r[2].strip():
            first = r[2].split("；")[0].split("，")[0].strip("（）[] ")
            if len(first) >= 2 and first.replace(" ", "") not in flat:
                miss_mean.append(f"{word} → {first}")
    if miss_word:
        problems.append(f"单词在源文本中找不到：{miss_word}")
    if miss_mean:
        problems.append(f"释义首片段找不到：{miss_mean}")

    # 反向
    heads = []
    for line in raw.splitlines():
        if line.startswith(("####", "----")):
            continue
        m = HEAD_PAT.match(line)
        if m:
            heads.append(m.group(2).strip())
    csv_words = {r[0].strip() for r in rows if r and r[0].strip()}
    missing = [h for h in heads if h not in csv_words]

    # 统计
    dup = [w for w, c in Counter(r[0].strip() for r in rows if r).items() if c > 1]
    print(f"CSV 数据行：{len(rows)}")
    print(f"正向：单词缺失 {len(miss_word)}，释义未匹配 {len(miss_mean)}")
    print(f"反向：文本带音标词条 {len(heads)}，CSV 未收录 {len(missing)}")
    print(f"重复词条 {len(dup)} 个（多词性拆行属正常）：{', '.join(dup[:8])}"
          + (" ..." if len(dup) > 8 else ""))
    print(f"最长释义 {max((len(r[2]) for r in rows if len(r) >= 3), default=0)} 字")

    if missing:
        problems.append(f"文本里有但 CSV 未收录：{missing}")
    if problems:
        print("\n需要处理：")
        for p in problems:
            print("  !", p)
        return 1
    print("\n校验通过。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
