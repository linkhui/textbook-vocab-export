#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按双栏顺序从「有文本层的教材 PDF」中提取指定单元的词表文本。

为什么需要这个脚本：教材词表是双栏排版，PDF 直接 extract_text() 会把左右栏
交错输出；而且词表按「板块 + 单元」分段，单元边界有两种完全不同的排版
（横跨整页的色块标题 / 栏内的单元小标签），必须分开处理。

用法：
    # 先探测：页码偏移 + 栏位 + 单元标签位置
    python extract_columns.py 教材.pdf --probe 70,73,84

    # 提取（页码一律写书上印的页码，脚本自动换算 PDF 页序）
    python extract_columns.py 教材.pdf --pages 70-73 --start-unit "Unit 1" \
        --stop-unit "Unit 2" -o out/Unit1_Reading.txt

    # 一页里只要某个单元那一段（如 p84 的 Listening and Viewing）
    python extract_columns.py 教材.pdf --pages 84 --start-unit "Unit 2" \
        --stop-unit "Unit 3" -o out/Unit2_Listening.txt

边界规则（按标签字号自动判定，无需手工指定）：
    字号 >= 15  色块大标题，横跨整页 → 整页按 y 截断
    字号 <  15  栏内单元标签       → 只截断标签所在栏，另一栏整栏保留
"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import pymupdf

COL_SPLIT_DEFAULT = 250.0   # 左栏行起点小于它，右栏大于等于它（A4 双栏教材的常见值）
BODY_MAX_SIZE = 13.0        # 正文最大字号；超过它视为标题/色块
LABEL_MIN_SIZE = 12.5       # 单元标签最小字号
BLOCK_LABEL_SIZE = 15.0     # 达到此字号视为横跨整页的色块标题


# ---------------------------------------------------------------- 基础解析
def page_lines(page):
    """返回页面所有文本行：{x0,y0,y1,size,text}。"""
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        for ln in b["lines"]:
            text = "".join(s["text"] for s in ln["spans"]).strip()
            if not text:
                continue
            size = max(s["size"] for s in ln["spans"])
            x0, y0, x1, y1 = ln["bbox"]
            out.append({"x0": x0, "y0": y0, "x1": x1, "y1": y1,
                        "size": size, "text": text})
    return out


def detect_offset(doc) -> int:
    """探测「印刷页码 + offset = 0-based 页序」。

    做法：统计每页页脚/页眉的纯数字与页序之差，取众数。
    """
    votes = Counter()
    for idx in range(len(doc)):
        page = doc[idx]
        h = page.rect.height
        for ln in page_lines(page):
            t = ln["text"].strip()
            if not re.fullmatch(r"\d{1,3}", t):
                continue
            if ln["y0"] > h * 0.88 or ln["y1"] < h * 0.12:
                votes[idx - int(t)] += 1
    if not votes:
        return 0
    return votes.most_common(1)[0][0]


def find_label(lines, unit):
    """在页内找单元标签行（可能是色块大标题，也可能是栏内小标签）。"""
    if not unit:
        return None
    for ln in lines:
        if ln["size"] >= LABEL_MIN_SIZE and ln["text"].strip() == unit:
            return ln
    return None


def body_lines(lines):
    """过滤掉标题、页码、页底注脚，只留正文行。"""
    out = [ln for ln in lines if ln["size"] < BODY_MAX_SIZE]
    out = [ln for ln in out if not re.fullmatch(r"\d{1,3}", ln["text"].strip())]
    out = [ln for ln in out if not ln["text"].startswith(("【注", "注："))]
    return out


# ---------------------------------------------------------------- 提取
def extract(doc, printed_pages, offset, start_unit=None, stop_unit=None,
            col_split=COL_SPLIT_DEFAULT):
    chunks = []
    for pp in printed_pages:
        idx = pp + offset
        if not (0 <= idx < len(doc)):
            raise SystemExit(f"印刷页 {pp} 换算出的 PDF 页序 {idx} 越界")
        lines = page_lines(doc[idx])
        start = find_label(lines, start_unit)
        stop = find_label(lines, stop_unit)
        body = body_lines(lines)

        def keep(ln):
            left = ln["x0"] < col_split
            # 连续双栏的阅读顺序是「左栏读到底 → 右栏读到底」，所以栏内标签
            # 在右栏时，左栏整栏都排在它之前（起始标签）／在左栏时，右栏整栏
            # 都排在它之后（结束标签）。这两种情况必须整栏丢弃，不能保留。
            if start:
                s_left = start["x0"] < col_split
                if start["size"] >= BLOCK_LABEL_SIZE:
                    if ln["y0"] <= start["y0"] + 4:      # 色块：整页截断
                        return False
                elif not s_left and left:                # 起始标签在右栏 → 左栏全丢
                    return False
                elif s_left and not left:                # 右栏整栏在标签之后 → 全留
                    pass
                elif ln["y0"] <= start["y0"] + 4:        # 同栏：截断
                    return False
            if stop:
                t_left = stop["x0"] < col_split
                if stop["size"] >= BLOCK_LABEL_SIZE:
                    if ln["y1"] >= stop["y0"] - 4:
                        return False
                elif t_left and not left:                # 结束标签在左栏 → 右栏全丢
                    return False
                elif not t_left and left:                # 左栏整栏在标签之前 → 全留
                    pass
                elif ln["y1"] >= stop["y0"] - 4:         # 同栏：截断
                    return False
            return True

        body = [ln for ln in body if keep(ln)]
        left = sorted([ln for ln in body if ln["x0"] < col_split],
                      key=lambda l: (round(l["y0"]), l["x0"]))
        right = sorted([ln for ln in body if ln["x0"] >= col_split],
                       key=lambda l: (round(l["y0"]), l["x0"]))

        buf = [f"########## 印刷页 {pp} ##########",
               f"---------- 左栏 ({len(left)} 行) ----------"]
        buf += [ln["text"] for ln in left]
        buf.append(f"---------- 右栏 ({len(right)} 行) ----------")
        buf += [ln["text"] for ln in right]
        chunks.append("\n".join(buf))
    return "\n\n".join(chunks)


# ---------------------------------------------------------------- 探测
def probe(doc, printed_pages, offset, col_split):
    print(f"PDF 共 {len(doc)} 页；探测到页码偏移 = {offset:+d}"
          f"（印刷页 + {offset} = 0-based 页序）")
    for pp in printed_pages:
        idx = pp + offset
        if not (0 <= idx < len(doc)):
            print(f"\n=== 印刷 {pp}：换算页序 {idx} 越界，跳过")
            continue
        page = doc[idx]
        lines = page_lines(page)
        print(f"\n=== 印刷 {pp} (idx {idx})  页面 {page.rect.width:.0f}×{page.rect.height:.0f}")
        print(f"    正文行 {len(body_lines(lines))}，大字号块 {sum(1 for l in lines if l['size'] >= BODY_MAX_SIZE)}")
        for ln in lines:
            if ln["size"] >= LABEL_MIN_SIZE and not re.fullmatch(r"\d{1,3}", ln["text"].strip()):
                kind = "色块/整页" if ln["size"] >= BLOCK_LABEL_SIZE else "栏内标签"
                col = "左" if ln["x0"] < col_split else "右"
                print(f"    [{kind}] {ln['text'][:30]!r} size={ln['size']:.1f} "
                      f"x={ln['x0']:.0f} y={ln['y0']:.0f} ({col}栏)")
        xs = sorted({round(l["x0"]) for l in body_lines(lines)})
        print(f"    行首 x 取值：{xs[:12]}{' ...' if len(xs) > 12 else ''}")
        if xs:
            gaps = [(xs[i], xs[i + 1]) for i in range(len(xs) - 1) if xs[i + 1] - xs[i] > 40]
            print(f"    栏间大空隙：{gaps if gaps else '未发现（确认 --col-split）'}")


# ---------------------------------------------------------------- CLI
def parse_pages(spec: str):
    pages = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            pages += list(range(int(a), int(b) + 1))
        else:
            pages.append(int(part))
    return pages


def main():
    ap = argparse.ArgumentParser(description="按双栏顺序提取教材词表文本")
    ap.add_argument("pdf")
    ap.add_argument("--pages", help="印刷页码，如 70-73,84")
    ap.add_argument("--offset", type=int, help="印刷页→页序偏移；缺省自动探测")
    ap.add_argument("--start-unit", help="本段起始单元标签，如 'Unit 2'（取标签之后）")
    ap.add_argument("--stop-unit", help="本段结束单元标签，如 'Unit 3'（取标签之前）")
    ap.add_argument("--col-split", type=float, default=COL_SPLIT_DEFAULT,
                    help=f"左右栏分界 x（默认 {COL_SPLIT_DEFAULT:.0f}）")
    ap.add_argument("--probe", help="只探测不提取，如 70,73,84")
    ap.add_argument("-o", "--out", help="输出 txt 路径")
    args = ap.parse_args()

    doc = pymupdf.open(args.pdf)
    offset = args.offset if args.offset is not None else detect_offset(doc)

    if args.probe:
        probe(doc, parse_pages(args.probe), offset, args.col_split)
        return

    if not args.pages:
        raise SystemExit("缺少 --pages")
    if not args.out:
        raise SystemExit("缺少 -o 输出路径")

    text = extract(doc, parse_pages(args.pages), offset,
                   args.start_unit, args.stop_unit, args.col_split)
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text(text, encoding="utf-8")
    n = len([l for l in text.splitlines() if l and not l.startswith(("####", "----"))])
    print(f"已写出 {args.out}（{n} 行正文）")


if __name__ == "__main__":
    sys.exit(main())
