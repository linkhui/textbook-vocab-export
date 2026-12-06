#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""表格 CSV -> 带边框的 Word 表格（打印用）。

版式：A4 纵向 + 双栏；全表黑色实线边框（外框 1pt / 内框 0.5pt）；
表头灰底加粗并跨页重复；单行不跨页断行；页脚居中页码。
标题单独占一节（单栏、横跨整页），表格在下一节（双栏）内自动跨栏流动。

数据列数由 --preset 决定（见 PRESETS）：
    words   单词 / 词性 / 释义（3 列，默认）
    phrases 词组 / 释义（2 列）

用法：
    python csv_to_docx_table.py 词表.csv
    python csv_to_docx_table.py 词表.csv -o 输出.docx --title "自定义标题"
    python csv_to_docx_table.py 词组表.csv --preset phrases --title "…（词组）"
"""
from __future__ import annotations

import argparse
import csv
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

# ---- 版式常量 -------------------------------------------------------------
FONT_LATIN = "Times New Roman"
FONT_CJK = "宋体"

PAGE_W_CM, PAGE_H_CM = 21.0, 29.7          # A4 纵向
MARGIN_TB_CM, MARGIN_LR_CM = 1.5, 1.2
COLUMN_COUNT = 2
COLUMN_GAP_CM = 0.6

# 双面打印用「对称页边距」（Word 的 mirror margins / 镜像页边距）：
# 内侧（装订边）加宽，奇偶页自动镜像 —— 奇数页内侧在左、偶数页内侧在右。
# 内侧 = MARGIN_LR_CM × MIRROR_INNER_FACTOR，外侧保持 MARGIN_LR_CM。
MIRROR_INNER_FACTOR = 1.3

# 列宽按「单词列 / 词性列基本不折行」定，**且随 BODY_PT 变化 —— 改字号必须重算**：
#   9pt   → 单词 2.09 / 词性 1.60cm
#   10pt  → 单词 2.47 / 词性 1.75cm   ← 当前字号
#   10.5pt → 单词 2.75 / 词性 1.95cm（释义列只剩 2.8cm，双栏不可行）
# 10pt 取 2.55 / 1.85（各留约 0.1cm 余量），余下给释义列 + 打钩列。
#
# ⚠️ 词性列的需求宽度是**阶梯式**的（PIL 实测 Times New Roman 10pt + 0.16cm 内边距）：
#   ≤12 字符（adj./adv./n.、n./adj./adv.）需 1.742cm  ← 全库 7097 行里只有 9 行超过这里
#   15~18 字符（adj./adv./pron.、n./adj./adv./prep.）需 2.20~2.56cm
# 所以在 1.75~2.19cm 之间取任何值，折行的都只是同样那 9 行（0.13%）。
# 取 1.85 是为了留渲染余量，同时把省下的宽度让给打钩列。
COL_WIDTHS_CM = (2.55, 1.85, 4.50)          # 第 3 项 = 释义 + 打钩位；打钩列从它扣 → 释义 3.30cm

# 打钩列：放在最右，表头留空，供打印后手写标记「已掌握」。
# 宽度从释义列扣（8.9cm 是双栏单栏的上限，不能靠加宽解决）。
# 2026-10-01 用户要求：词性列收窄，省下的宽度全给这里 → 0.70 加宽到 1.20cm。
CHECK_COL_CM = 1.20
BODY_PT = 10.0                              # 双栏 + 4 列的上限：10.5pt 会把释义列压到 2.8cm
TITLE_PT = 12.0

# ---- 版式预设 -------------------------------------------------------------
# 数据列数不同的表（单词表 3 列 / 词组表 2 列）共用同一套 OOXML 机制，只换列规格。
#   cols    : 数据列数（不含打钩列）
#   widths  : 各列宽 cm；**最后一项 = 末列 + 打钩位**，打钩列从它扣（8.9cm 是双栏单栏上限）
#   center  : 需要居中的列号（0 起）；第 0 列一律加粗左对齐
#
# 词组表实测（p8-14，240 行，PIL 10pt Times New Roman + 0.159cm 内边距）：
#   词组列最长整条 6.05cm、最长**不可拆分 token** 3.11cm（on/take/follow/listen）
#   → 取 3.60cm：整条会折行（62 行），但**没有单词被劈开**（可用 135.5px > 116px）
#   释义列最长整条 5.39cm → 取 4.10cm，只有 7 行折行，属长文本列正常范围
#   合计 3.60 + 4.10 + 打钩 1.20 = 8.90cm；240 行折行 66 行 → **3 页**
PRESETS = {
    "words": {
        "cols": 3,
        "widths": COL_WIDTHS_CM,            # 2.55 / 1.85 / 4.50 → 扣打钩后 释义 3.30
        "center": {1},                      # 词性列居中
        "desc": "单词 / 词性 / 释义 (+打钩)",
    },
    "phrases": {
        "cols": 2,
        "widths": (3.60, 5.30),             # 词组 / (释义 4.10 + 打钩 1.20)
        "center": set(),
        "desc": "词组 / 释义 (+打钩)",
    },
}

OUTER_BORDER_SZ = 8                         # 1/8 pt -> 1pt
INNER_BORDER_SZ = 4                         # 1/8 pt -> 0.5pt
HEADER_FILL = "D9D9D9"
CELL_PAD_DXA = 45                           # 左右内边距 0.08cm（收窄，给正文让位）


def _el(tag: str, **attrs) -> OxmlElement:
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


# ---- 节 / 分栏 ------------------------------------------------------------
def inner_margin_cm(mirror: bool) -> float:
    return MARGIN_LR_CM * MIRROR_INNER_FACTOR if mirror else MARGIN_LR_CM


def body_width_cm(mirror: bool = False) -> float:
    """正文（可排版）宽度：页宽 − 内侧 − 外侧。"""
    return PAGE_W_CM - inner_margin_cm(mirror) - MARGIN_LR_CM


def avail_table_width_cm(mirror: bool = False) -> float:
    """单张表格能占的最大宽度 = 单栏宽（分栏后每栏都要放得下一张表）。"""
    return (body_width_cm(mirror) - COLUMN_GAP_CM * (COLUMN_COUNT - 1)) / COLUMN_COUNT


def fit_widths(widths, avail_cm: float, data_idxs, floor_cm: float = 1.6):
    """把列宽压到 avail_cm 以内（超宽时先缩最后一个数据列，到底再按比例分摊）。

    返回 (新列宽, 缩掉的厘米数)。不超宽时原样返回。
    """
    total = sum(widths)
    if total <= avail_cm + 1e-9:
        return tuple(widths), 0.0
    deficit = total - avail_cm
    w = list(widths)
    last = data_idxs[-1]
    take = min(deficit, max(0.0, w[last] - floor_cm))
    w[last] -= take
    deficit -= take
    if deficit > 1e-9:
        others = [i for i in data_idxs if i != last]
        pool = sum(max(0.0, w[i] - floor_cm) for i in others)
        if pool > 0:
            for i in others:
                w[i] -= deficit * max(0.0, w[i] - floor_cm) / pool
    return tuple(w), total - sum(w)


def enable_mirror_margins(doc) -> None:
    """打开「对称页边距」——必须写进 settings.xml，python-docx 没有对应 API。

    ⚠️ CT_Settings 的子元素**有 schema 顺序**，`w:mirrorMargins` 的位置在
    `zoom` 之后、`activeWritingStyle`/`proofState`/`defaultTabStop` **之前**。
    插错位置严格校验的 Word 会报「文件损坏」，所以这里用 `addprevious` 挂到
    第一个出现的后继元素前面，而不是裸 `append`。
    """
    settings = doc.settings.element
    if settings.find(qn("w:mirrorMargins")) is not None:
        return
    el = OxmlElement("w:mirrorMargins")
    for tag in ("w:activeWritingStyle", "w:proofState", "w:formsDesign",
                "w:defaultTabStop", "w:compat"):
        anchor = settings.find(qn(tag))
        if anchor is not None:
            anchor.addprevious(el)
            return
    settings.append(el)


def set_columns(section, num: int = COLUMN_COUNT, gap_cm: float = COLUMN_GAP_CM) -> None:
    """写 w:cols —— editor_sdk 不暴露分栏，只能直接改 OOXML。"""
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    cols.set(qn("w:num"), str(num))
    cols.set(qn("w:space"), str(int(round(gap_cm * 567))))
    cols.set(qn("w:equalWidth"), "1")


def setup_section(section, columns: int = 1, mirror: bool = False) -> None:
    section.page_width = Cm(PAGE_W_CM)
    section.page_height = Cm(PAGE_H_CM)
    section.top_margin = Cm(MARGIN_TB_CM)
    section.bottom_margin = Cm(MARGIN_TB_CM)
    # mirror=True 时 left 是**内侧**、right 是**外侧**（OOXML 语义如此）
    section.left_margin = Cm(inner_margin_cm(mirror))
    section.right_margin = Cm(MARGIN_LR_CM)
    set_columns(section, columns)


# ---- 文本格式 -------------------------------------------------------------
def style_run(run, size: float = BODY_PT, bold: bool = False) -> None:
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = FONT_LATIN
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), FONT_LATIN)
    r_fonts.set(qn("w:hAnsi"), FONT_LATIN)
    r_fonts.set(qn("w:eastAsia"), FONT_CJK)


def tighten(paragraph, align=None) -> None:
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    if align is not None:
        paragraph.alignment = align


# ---- 表格 -----------------------------------------------------------------
def set_table_borders(table, outer_sz: int = OUTER_BORDER_SZ, inner_sz: int = INNER_BORDER_SZ) -> None:
    tbl_pr = table._tbl.tblPr
    old = tbl_pr.find(qn("w:tblBorders"))
    if old is not None:
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for tag, sz in (("top", outer_sz), ("left", outer_sz), ("bottom", outer_sz),
                    ("right", outer_sz), ("insideH", inner_sz), ("insideV", inner_sz)):
        borders.append(_el("w:" + tag, val="single", sz=sz, space=0, color="000000"))
    tbl_pr.insert_element_before(
        borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
        "w:tblCaption", "w:tblDescription")


def set_cell_margins(table, left: int = CELL_PAD_DXA, right: int = CELL_PAD_DXA,
                     top: int = 0, bottom: int = 0) -> None:
    tbl_pr = table._tbl.tblPr
    old = tbl_pr.find(qn("w:tblCellMar"))
    if old is not None:
        tbl_pr.remove(old)
    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        mar.append(_el("w:" + tag, w=val, type="dxa"))
    tbl_pr.insert_element_before(mar, "w:tblLook", "w:tblCaption", "w:tblDescription")


def set_col_widths(table, widths_cm) -> None:
    tbl_pr = table._tbl.tblPr
    old = tbl_pr.find(qn("w:tblLayout"))
    if old is not None:
        tbl_pr.remove(old)
    tbl_pr.insert_element_before(_el("w:tblLayout", type="fixed"),
                                 "w:tblCellMar", "w:tblLook",
                                 "w:tblCaption", "w:tblDescription")

    table.autofit = False
    for i, w in enumerate(widths_cm):
        table.columns[i].width = Cm(w)
    for row in table.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)

    total_dxa = str(int(round(sum(widths_cm) * 567)))
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = _el("w:tblW", w=total_dxa, type="dxa")
        tbl_pr.insert(0, tbl_w)
    else:
        tbl_w.set(qn("w:w"), total_dxa)
        tbl_w.set(qn("w:type"), "dxa")


def set_row_flags(row, header: bool = False) -> None:
    """单行不跨页断行；表头行跨页重复。注意 trPr 子元素有顺序要求。"""
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(_el("w:cantSplit"))
    if header and tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(_el("w:tblHeader"))


def shade_cell(cell, fill: str = HEADER_FILL) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    old = tc_pr.find(qn("w:shd"))
    if old is not None:
        tc_pr.remove(old)
    tc_pr.insert_element_before(
        _el("w:shd", val="clear", color="auto", fill=fill),
        "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")


def fill_cell(cell, text: str, *, bold: bool = False, align=WD_ALIGN_PARAGRAPH.LEFT,
              fill: str | None = None) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    tighten(p, align)
    style_run(p.add_run(text), bold=bold)
    if fill:
        shade_cell(cell, fill)


def add_page_number(paragraph) -> None:
    run = paragraph.add_run()
    style_run(run, size=BODY_PT)
    begin = _el("w:fldChar", fldCharType="begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    end = _el("w:fldChar", fldCharType="end")
    for node in (begin, instr, end):
        run._r.append(node)


# ---- 读数据 ---------------------------------------------------------------
def _read_xlsx(path: Path) -> list[list[str]]:
    """解析 xlsx（只取前四列 A~D，词表够用）。"""
    import re
    import zipfile
    from xml.etree import ElementTree as ET

    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    z = zipfile.ZipFile(path)
    shared: list[str] = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(ns + "si"):
            shared.append("".join(t.text or "" for t in si.iter(ns + "t")))
    sheet = next(n for n in z.namelist()
                 if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))

    out: list[list[str]] = []
    for row in ET.fromstring(z.read(sheet)).iter(ns + "row"):
        cells: dict[str, str] = {}
        for c in row.findall(ns + "c"):
            col = re.match(r"[A-Z]+", c.get("r")).group()
            ctype, v = c.get("t"), c.find(ns + "v")
            if ctype == "s" and v is not None:
                cells[col] = shared[int(v.text)]
            elif ctype == "inlineStr":
                cells[col] = "".join(x.text or "" for x in c.iter(ns + "t"))
            else:
                cells[col] = (v.text or "") if v is not None else ""
        out.append([cells.get(k, "") for k in ("A", "B", "C", "D")])
    return out


def read_rows(path: Path) -> list[list[str]]:
    """读表格数据，自动跳过空行。

    ⚠️ 用户常把 Excel 文件存成 .csv 扩展名、内容却仍是 xlsx（ZIP 魔数 `PK`）——
    这时按 xlsx 解析，别指望 csv 模块能读。
    """
    with path.open("rb") as fh:
        if fh.read(2) == b"PK":
            rows = _read_xlsx(path)
        else:
            with path.open(encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))
    return [r for r in rows if any(c.strip() for c in r)]


# ---- 主流程 ---------------------------------------------------------------
def build(csv_path: Path, out_path: Path, title: str | None,
          check_col: bool = True, with_header: bool = False,
          preset: str = "words", widths_override=None,
          mirror_margin: bool = False) -> tuple[int, int]:
    spec = PRESETS[preset]
    ncol = spec["cols"]

    rows = read_rows(csv_path)
    if not rows:
        raise SystemExit(f"表格为空：{csv_path}")

    # 数据列数由预设决定；行短了补空串，长了截断（打钩列由脚本自己加，不读 CSV）
    def take(r: list[str]) -> list[str]:
        return (r + [""] * ncol)[:ncol]

    header, body = take(rows[0]), [take(r) for r in rows[1:]]

    doc = Document()
    if mirror_margin:
        enable_mirror_margins(doc)

    # 第 0 节：标题（单栏，横跨整页）
    sec_title = doc.sections[0]
    setup_section(sec_title, columns=1, mirror=mirror_margin)
    if title:
        p = doc.add_paragraph()
        tighten(p, WD_ALIGN_PARAGRAPH.CENTER)
        style_run(p.add_run(title), size=TITLE_PT, bold=True)

    # 第 1 节：表格（双栏，表格自动跨栏流动）
    sec_body = doc.add_section(WD_SECTION.CONTINUOUS)
    setup_section(sec_body, columns=COLUMN_COUNT, mirror=mirror_margin)

    if widths_override is not None:     # 显式覆盖（换页码段遇到更长词组时用）
        base = tuple(widths_override)
        if len(base) != ncol:
            raise SystemExit(f"--widths 需要 {ncol} 个数（预设 {preset}），收到 {len(base)} 个")
    else:
        base = tuple(spec["widths"])
    if check_col:                       # 打钩列在最右，宽度从末列扣
        widths = base[:-1] + (base[-1] - CHECK_COL_CM, CHECK_COL_CM)
    else:
        widths = base
    data_idxs = list(range(len(widths) - (1 if check_col else 0)))
    widths, shrunk = fit_widths(widths, avail_table_width_cm(mirror_margin), data_idxs)
    if shrunk:
        print(f"  提示：对称页边距下正文变窄，列宽合计已缩 {shrunk:.2f}cm → "
              + " / ".join(f"{w:.2f}" for w in widths))
    last = len(widths) - 1
    center_cols = spec["center"]

    table = doc.add_table(rows=1, cols=len(widths))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    if with_header:
        for i, txt in enumerate(header):
            fill_cell(table.rows[0].cells[i], txt, bold=True,
                      align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEADER_FILL)
        if check_col:                   # 打钩列表头留空
            fill_cell(table.rows[0].cells[last], "", fill=HEADER_FILL)
        set_row_flags(table.rows[0], header=True)

    for i, r in enumerate(body):
        if i == 0 and not with_header:  # 复用第一行，避免生成无行的空表格
            row = table.rows[0]
        else:
            row = table.add_row()
        set_row_flags(row)
        cells = row.cells
        fill_cell(cells[0], r[0], bold=True)
        for j in range(1, ncol):
            fill_cell(cells[j], r[j],
                      align=WD_ALIGN_PARAGRAPH.CENTER if j in center_cols
                      else WD_ALIGN_PARAGRAPH.LEFT)
        if check_col:                   # 打钩列留空，供手写
            fill_cell(cells[last], "")

    set_col_widths(table, widths)
    set_table_borders(table)
    set_cell_margins(table)

    footer_p = sec_title.footer.paragraphs[0]
    tighten(footer_p, WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number(footer_p)

    doc.save(out_path)
    return len(header), len(body)


def main() -> None:
    ap = argparse.ArgumentParser(description="词表 CSV -> 带边框的 Word 表格（打印用）")
    ap.add_argument("csv_path", type=Path)
    ap.add_argument("-o", "--out", type=Path, default=None)
    ap.add_argument("--title", default=None, help="标题文字；传空字符串则不加标题")
    ap.add_argument("--no-check-col", action="store_true",
                    help="不生成最右的打钩列（默认生成）")
    ap.add_argument("--with-header", action="store_true",
                    help="保留表头行（默认不生成表头）")
    ap.add_argument("--preset", choices=sorted(PRESETS), default="words",
                    help="版式预设：" + "；".join(f"{k}={v['desc']}" for k, v in sorted(PRESETS.items())))
    ap.add_argument("--widths", default=None,
                    help="显式覆盖列宽（cm，逗号分隔，个数须等于预设的数据列数；"
                         "最后一项含打钩位）")
    ap.add_argument("--mirror-margin", action="store_true", dest="mirror_margin",
                    help=f"对称页边距（双面打印装订用）：内侧 = 左右边距 × {MIRROR_INNER_FACTOR}，"
                         f"外侧不变，奇偶页自动镜像")
    args = ap.parse_args()

    csv_path: Path = args.csv_path
    out_path: Path = args.out or csv_path.with_suffix(".docx")
    title = args.title if args.title is not None else csv_path.stem
    widths_override = ([float(x) for x in args.widths.split(",")]
                       if args.widths else None)

    n_col, n_row = build(csv_path, out_path, title,
                         check_col=not args.no_check_col,
                         with_header=args.with_header,
                         preset=args.preset,
                         widths_override=widths_override,
                         mirror_margin=args.mirror_margin)
    print(f"已生成：{out_path}")
    print(f"表头 {n_col} 列 / 数据 {n_row} 行")


if __name__ == "__main__":
    main()
