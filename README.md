# textbook-vocab-export

一个 AI Agent Skill：把高中英语教材 PDF 里的双栏词表，导出成**能打印出来背的 A4 双栏单词表**。

从教材 PDF 出发，产出三件东西：

```
教材.pdf
   ↓  ① 按栏顺序提取
Unit1_Reading_p70-73.txt     纯文本，保留音标和英文释义原文，方便回查
   ↓  ② 逐条整理
选择性必修一_Unit1_词汇_p70-73_p84.csv    单词,词性,释义,打钩
   ↓  ③ 排版
选择性必修一_Unit1_词汇_p70-73_p84.docx   A4 双栏 / 10pt / 右侧打钩列
```

## 解决什么问题

教材后面的单词表排得很漂亮，但你没法用它。

- **复制出来是乱的**：双栏排版，PDF 直接取文本会把左右栏交错输出
- **音标是乱码**：嵌入字体把 `ə` `ɪ` 映射成 `@` `I`，`/ˈfriːkwəntli/` 变成 `/'fri:kw@ntlI/`
- **释义会被拆开**：一个词条的释义可能从上一页底部延伸到下一页顶部，或者从左栏末尾接到右栏开头
- **手抄不现实**：一个单元七八十个词，一册书两三百个

## 它处理了哪些真实版式问题

这些都是实际踩出来的，不是假设：

| 问题 | 表现 |
|---|---|
| 页码偏移 | 印刷页码 ≠ PDF 页序（常见差 4–8 页），脚本自动探测 |
| 固定边距吃词 | 页顶/页底的跨页续行被当成页眉页脚切掉，**不报错**，只是静默少词 |
| 单元边界在页面中间 | 同一页上半是 Unit 1 结尾、下半是 Unit 2 开头 |
| 两种单元标签 | `18pt` 横跨整页的色块 vs `13pt` 栏内小标签，截断逻辑完全相反 |
| 连续双栏要取窗口 | 左栏有 Unit 1/2、右栏有 Unit 3/4 交错时，取 Unit 2 = 左栏下半 + 右栏上半 |
| 板块不止一个 | 一个单元的词汇横跨 `Reading` 和 `Listening and Viewing` 两个板块，只取前者会漏 3–7 词 |

## 安装

克隆到用户级 skills 目录（或项目级 `.workbuddy-ai/skills/`）：

```bash
git clone https://github.com/linkhui/textbook-vocab-export.git \
  ~/.workbuddy-ai/skills/textbook-vocab-export
```

依赖两个第三方包：

```bash
pip install pymupdf python-docx
```

- `pymupdf` — `extract_columns.py` 读 PDF 用
- `python-docx` — `csv_to_docx_table.py` 生成 Word 用

`check_csv.py` 是纯标准库，不需要额外安装。除这两个 Python 包外，本 skill 不依赖任何其他 skill。

## 用法

### 第 1 步 探路（必做）

```bash
python scripts/extract_columns.py 教材.pdf --probe 70,73,84
```

输出三件关键信息：**页码偏移**、**单元标签的字号与所在栏**、**栏间空隙位置**。跳过这步后面必然出错。

### 第 2 步 提取文本

```bash
# Reading 板块：一个单元占几页
python scripts/extract_columns.py 教材.pdf --pages 70-73 \
    --start-unit "Unit 1" --stop-unit "Unit 2" -o Unit1_Reading.txt

# Listening 板块：一页里只有几行
python scripts/extract_columns.py 教材.pdf --pages 84 \
    --start-unit "Unit 1" --stop-unit "Unit 2" -o Unit1_Listening.txt
```

`--pages` 一律写**书上印的页码**，脚本内部换算页序。

### 第 3 步 整理成 CSV

读 txt，**逐条整理**。不要写自动解析器 —— 释义中英混排、括号套括号、一行可能同时有词条和释义，正则必然出错。

格式规范见 [`references/csv-rules.md`](references/csv-rules.md)，要点：

- 四列 `单词,词性,释义,打钩`，打钩列留空
- 释义只留中文，去掉英文解释和音标
- 同一词多词性 → 拆成多行，各自配对应释义
- 短语、地名、人名 → 词性列留空
- UTF-8 **带 BOM**，Excel 双击不乱码

写完立刻校验：

```bash
python scripts/check_csv.py 词表.csv --txt Unit1_Reading.txt Unit1_Listening.txt
```

- **正向**：CSV 里每个单词和释义片段必须能在 txt 找到 → 抓错字、抓编造
- **反向**：txt 里每个带音标的词条必须被收录 → 抓漏词

退出码非 0 就修，不要绕过。

### 第 4 步 出打印稿

用仓库自带的排版脚本（从 `csv-to-print-docx` skill 复制而来，无需安装其他 skill）：

```bash
python scripts/csv_to_docx_table.py 词表.csv --preset words \
    --title "选择性必修一 Unit 1 词汇（P70-P73、P84）" -o 词表.docx
```

> 支持 `--preset words`（带打钩列）和 `--preset phrases`（词组表）。需要合并多段、批量出稿、挖空版等进阶功能时，改用 `csv-to-print-docx` skill 的完整版。

出稿后逐格核对 CSV 与 docx，差异必须为 0。

## 实测数据

外研版《选择性必修 第一册》：

| 单元 | 行数 | 去重词条 | 页码 |
|---|---|---|---|
| Unit 1 | 94 | 87 | P70-73 + P84 |
| Unit 2 | 78 | 73 | P73-76 + P84 |
| Unit 3 | 81 | 79 | P76-79 + P84 |
| **合计** | **253** | **238** | |

253 行比 238 个词条多出的部分，是同一词多词性拆行（`volunteer` 名词/动词各一行）。

## 文件结构

```
textbook-vocab-export/
├── SKILL.md                      # 完整工作流与已知坑
├── references/
│   ├── layout-rules.md           # 坐标系统、三种典型页型、过滤规则
│   └── csv-rules.md              # 字段定义、释义写法、命名规范
└── scripts/
    ├── extract_columns.py        # 双栏提取器（探路 + 提取）
    ├── check_csv.py              # 正反双向校验
    └── csv_to_docx_table.py      # A4 双栏打印稿排版器
```

## 适用范围

**适用**：有文本层（能选中复制文字）的双栏教材 PDF，按「板块 → 单元」组织词表的排版。

**不适用**：扫描件。先用 OCR 工具转出文本，再从第 3 步开始。

## 已知坑

完整清单见 [`SKILL.md`](SKILL.md) 的「已知坑」一节，最关键的几条：

- **不要用固定边距过滤页眉页脚**，会静默丢掉跨页续行
- **两套边界逻辑必须分开**，用字号判断（≥15 色块 / <15 栏内），不要用标签宽度
- **音标乱码不用修**，那是字体编码问题，中文释义正常，音标本来也不进 CSV
- **释义会跨栏跨页**，第二个义项可能在右栏顶部或下一页开头，别当成新词条
- **教材词性可能印错**，发现时按实际词性收，并在回复里说明

## License

[MIT](LICENSE) © 2026 linkhui

可自由使用、修改、分发、商用，保留版权声明即可。
