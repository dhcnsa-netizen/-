---
name: hs-physics-handout
description: >-
  Build polished, print-ready 高中物理复习讲义 / 学案 (.docx) from exam papers or
  problem sets, organized by the 人教版 textbook knowledge system. Produces a
  student edition (无解析) and/or a teacher edition (含解析) with topic banners,
  核心知识梳理 / 典型例题 / 方法归纳 / 随堂练习 sections, 高频考点 & 易错警示 callout boxes,
  problem cards, green solution boxes, zebra tables, embedded figures, a TOC, and
  formulas that render correctly in BOTH WPS and Microsoft Word. Use this whenever
  the user wants to make a 高中物理讲义/学案/复习资料/教辅 from 真题/原卷/试卷, asks to
  "把这套题整理成讲义", "做成学案", "出学生版和教师版", needs 受力分析+气体定律/电磁感应 等
  模型化的例题解析, or when Word formulas show up garbled in WPS and need rebuilding.
  Works for any 高中物理 module (力学/电磁学/热学/光学/近代物理), not only 热学.
---

# 高中物理复习讲义生成器 (HS Physics Handout)

Turn 物理真题/原卷 into a commercial-quality 复习讲义 (`.docx`) that opens cleanly in
WPS. The hard parts — WPS-safe formulas and book-quality layout — are handled by a
bundled library, so you spend your effort on physics content, not XML.

## When to use

- "把这份期末/期中真题按考点整理成复习讲义 / 学案"
- "出学生版（只有题）和教师版（含解析）"
- "热学/电磁感应/机械能/静电场……做成讲义"
- "Word 里的公式在 WPS 打开乱码，帮我重新排版生成"

## Source convention

物理资料通常成对出现：`（原卷版）`+`（解析版）`，或 `学生版`+`教师版`。原卷版给题干、
解析版给【答案】【详解】。教师版讲义的解析必须忠实取自解析版原文，不要自行臆造。

## Workflow

### 1. 抽取源文件

```bash
python scripts/extract_docx.py "专题05 热学（原卷版）.docx" --out-dir extracted_q
python scripts/extract_docx.py "专题05 热学（解析版）.docx" --out-dir extracted_a   # 若有
```

得到 `text.txt`（逐段文字，用于阅读、复制题干与解析）和 `img/`（全部插图，直接用于讲义）。

**关键陷阱：** 用 MathType/公式对象插入的数据不会被抽取成文字，`text.txt` 里可能缺失或
出现 `false`。脚本会告警。遇到时必须打开原文件（WPS/Word）肉眼读出数值——绝不杜撰；
数据无法恢复的题，就不要选作例题。

### 2. 先做考点分析（动笔前）

通读 `text.txt`，把每道题按知识点归类，做一张"考点 → 题号 → 频次"覆盖表，先发给用户确认。
**讲义按教材知识体系组织，不按题目出现顺序。题目是支撑知识点的证据，而不是反过来。**

### 3. 知识点编排顺序（人教版章节顺序）

讲义骨架必须遵循教材逻辑。各模块参考主线见 `references/physics_workflow.md`，例如热学：
分子动理论 → 气体实验定律与理想气体状态方程 → 热力学第一定律 → 热力学第二定律。

### 4. 每个专题的固定四段结构

```
专题 N  <知识主线名>
  一、核心知识梳理   ← 基本概念 / 重要规律 / 物理意义 / 易错点 / 高频考点（按教材顺序）
  二、典型例题        ← 保留题干 + 标注考查考点 + 详细过程 + 规范答案（题目取自原卷）
  三、方法归纳        ← 解题模型 / 常见题型 / 解题步骤 / 易错原因
  四、随堂练习        ← 额外 2~3 道同类题 + 参考答案
```

- 用 `callout("【高频考点】", ..., kind="hot")` 标注高频内容，`kind="warn"` 标注【易错警示】。
- 学生版：只放 `problem(...)` 题目卡，不放解析。
- 教师版：每道例题后加一个绿色 `solution(answer, details)` 解析框。

### 5. 例题与图示规范

- **题干逐字保留**，照原卷复制（把抽取时被压平的分式如 `VATA=VBTB` 还原成可读的
  `V_A/T_A=V_B/T_B`）。
- **图示**用 `image(name, width_cm)` 直接引用抽取出的 `img/` 文件（小图 ~5cm，整行图 ≤13cm）。
- **解答题**解析遵循物理模型化套路（详见 `references/physics_workflow.md`），例如气体题：
  "受力分析定压强 → 选定律列方程 → 代入求解"；电磁感应题："找变化定方向 → 求 EMF → 等效电路"。
- **选择题**解析逐项 A/B/C/D 辨析，结尾"故选 X"。

### 6. 写内容脚本驱动 builder

只写内容，排版交给库。最小骨架：

```python
import sys; sys.path.insert(0, "scripts")
from handout_builder import Handout

h = Handout(title="高二物理热学专题复习讲义",
            edition="教师版·含解析",           # 学生版用 "" 或 "学生版"，并去掉所有 solution()
            subtitle="人教版 · 选择性必修第三册",
            topics=["专题一　分子动理论", "专题二　气体实验定律与状态方程"],
            image_dir="extracted_a/img")
h.cover()
h.h1("专题一　分子动理论")
h.h2("一、核心知识梳理")
h.h3("1. 分子大小")
h.text("分子直径数量级约为 10⁻¹⁰ m。")
h.formula_box(r"N_{A}=6.02×10^{23}\ mol^{-1}")
h.callout("【高频考点】", "油膜法 d=V/S 是高频实验。", kind="hot")
h.example(1, "分子力与浸润")
h.problem([("t","3．露珠凝结于荷叶上…（　　）"), ("img","image1.jpeg",5.0),
           ("t","A．… B．…")])
h.solution("B", [("t","表面分子间距大，表现为引力，故选B。")])
h.page_break()
h.save("output/讲义_教师版.docx")
```

方法清单与公式语法见 `references/api_and_formulas.md`；完整可运行模板见
`references/example_build.py`；各物理模块的知识主线与解题模型见
`references/physics_workflow.md`。

### 7. 生成、校验、交付

```bash
python your_script.py
```

用 python-docx 复核段落/表格数量，并尽量打开文件给用户看。提醒用户在目录处
**右键 → 更新域** 生成页码。通常同时产出"学生版 + 教师版"两份。

## Dependencies

`pip install python-docx`（抽取脚本仅用标准库）。假定有中文字体（宋体/黑体）与
Times New Roman——Windows + WPS/Office 默认即满足。

## Quality bar

- 公式必须在 WPS 正确显示——这是本 skill 存在的核心理由。永远通过 `handout_builder`
  渲染（内部走 `latex_to_linear`），绝不把原始 LaTeX 命令作为可见文字输出。
- 按教材知识体系组织，不按题目顺序。
- 高频内容标【高频考点】，陷阱标【易错警示】。
- 题干与解析忠实于原卷/解析版。
