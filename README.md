# textbook-vocab-export

一个 AI Agent Skill：把高中英语教材 PDF 里的双栏词表，导出成**能打印出来背的 A4 双栏单词表**。

从教材 PDF 出发，产出三件东西：

```
教材.pdf
   ↓  ① 按栏顺序提取
Unit1_Reading_p70-73.txt     纯文本，保留音标和英文释义原文，方便回查
   ↓  ② 逐条整理
Unit1_词汇_p70-73_p84.csv    单词,词性,释义,打钩
   ↓  ③ 排版
Unit1_词汇_p70-73_p84.docx   A4 双栏 / 10pt / 右侧打钩列
```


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


```bash
python scripts/csv_to_docx_table.py 词表.csv --preset words \
    --title "选择性必修一 Unit 1 词汇（P70-P73、P84）" -o 词表.docx
```

> 支持 `--preset words`（带打钩列）和 `--preset phrases`（词组表）。需要合并多段、批量出稿、挖空版等进阶功能时，改用 `csv-to-print-docx` skill 的完整版。

出稿后逐格核对 CSV 与 docx，差异必须为 0。

## 示例

**输入** —— 外研版《选择性必修 第一册》P70，Unit 1 词表，教材原页的双栏排版：

<a href="example/Unit1.png"><img src="example/Unit1.png" width="560" alt="教材原页：Unit 1 词表"></a>

**输出** —— 导出后的打印稿，A4 双栏、10pt、右侧留一列打钩位：

<a href="example/unit1_words.png"><img src="example/unit1_words.png" width="560" alt="导出后的打印稿"></a>

## 文件结构

```
textbook-vocab-export/
├── SKILL.md                      # 完整工作流与已知坑
├── README.md
├── LICENSE
├── references/
│   ├── layout-rules.md           # 坐标系统、三种典型页型、过滤规则
│   └── csv-rules.md              # 字段定义、释义写法、命名规范
├── example/
│   ├── Unit1.png                 # 教材原页（输入）
│   └── unit1_words.png           # 导出后的打印稿（输出）
└── scripts/
    ├── extract_columns.py        # 双栏提取器（探路 + 提取）
    ├── check_csv.py              # 正反双向校验
    └── csv_to_docx_table.py      # A4 双栏打印稿排版器
```

## 适用范围

**适用**：有文本层（能选中复制文字）的双栏教材 PDF，按「板块 → 单元」组织词表的排版。

**不适用**：扫描件。先用 OCR 工具转出文本，再从第 3 步开始。


## License

[MIT](LICENSE) © 2026 linkhui

可自由使用、修改、分发、商用，保留版权声明即可。
