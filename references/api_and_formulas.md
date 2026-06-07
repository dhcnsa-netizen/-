# API & Formula Reference

Read this when writing a content script. The `Handout` class lives in
`scripts/handout_builder.py`.

## Constructor

```python
Handout(
    title="复习讲义",            # cover title
    subtitle="",                # cover subtitle line (e.g. textbook name)
    edition="",                 # e.g. "教师版·含解析"; empty -> student edition
    topics=[],                  # list of strings shown in the cover topic box
    image_dir=".",              # folder where image(...) looks up figures
    body_font="宋体",
    head_font="黑体",
    math_font="Times New Roman",
)
```

Re-theme by overriding palette attributes after construction, e.g.
`h.NAVY = (0x55, 0x0A, 0x0A)` (RGB tuple), or the hex fills inside methods. The
defaults are a blue/navy commercial-handout look.

## Methods (in rough order of use)

| Method | Purpose |
|---|---|
| `cover()` | Title page + topic box + TOC field, then a page break. |
| `h1(title)` | Topic banner (white text on navy bar). One per 专题. |
| `h2(title)` | Section bar (white on blue). e.g. 一、核心知识梳理. |
| `h3(title)` | Sub-heading with a blue underline rule. |
| `text(s, bold_lead=None, color=None)` | Body paragraph. `bold_lead` prints a bold prefix (e.g. `"解析："`). |
| `bullet(s, lead=None)` | Bulleted item; `lead` is a bold navy inline label. |
| `formula(s, center=True)` | A centered formula line (LaTeX subset, see below). |
| `formula_box(s)` | A formula inside a light-amber highlight box. |
| `table(headers, rows, widths)` | Zebra-striped table. `widths` in cm, summed = table width (content width ≈ 16.6 cm on A4). |
| `callout(label, text, kind)` | Shaded box. `kind="hot"` = blue 高频考点; `kind="warn"` = red 易错警示. |
| `example(n, topic)` | Orange "【例n】【考查考点】…" line above a problem card. |
| `problem(items)` | Light-blue problem card. `items` = list of `("t", text)` or `("img", name, width_cm)`. |
| `solution(answer, details)` | Green answer/解析 box (teacher edition). `details` = list of `("t", text)` / `("f", formula)` / `("b", bold_lead, text)`. |
| `image(name, width_cm)` | Centered figure from `image_dir`. Missing files render a gray placeholder, not a crash. |
| `page_break()` | Hard page break (use between 专题). |
| `toc()` | Insert a TOC field by itself (cover() already does this). |
| `save(path)` | Write the .docx (creates parent dirs). |

All content methods accept `container=<cell>` to nest inside a box, but you rarely
need that — `problem`/`solution` handle their own containers.

## Formula syntax (the LaTeX subset)

Pass these strings to `formula`, `formula_box`, or a `("f", ...)` solution detail.
Use a Python raw string (`r"..."`) so backslashes survive.

| You write | Renders as | Notes |
|---|---|---|
| `_{...}` | subscript | `p_{A}` → p&#8323;... real subscript run; works for letters & 中文 |
| `^{...}` | superscript | `10^{-3}` → 10⁻³ |
| `\dfrac{a}{b}` / `\frac{a}{b}` | a/b | inline slash; parens added automatically when the numerator/denominator contains operators |
| `\sqrt{x}` | √(x) | |
| `\sqrt[3]{x}` | ∛(x) | only cube root has a dedicated glyph; other degrees become `(x)^{1/n}` |
| `\quad` / `\qquad` | spacing | |
| `×`, `·`, `=`, `≈`, `⇒`, `Δ`, `π`, `η` | literal | just type the Unicode character directly |
| `\%` | % | |

ASCII letters are auto-italicized (variable convention); digits, operators, and
Chinese stay upright.

**Examples**

```python
h.formula(r"N_{A}=6.02×10^{23}\ mol^{-1}")
h.formula(r"\dfrac{p_{1}V_{1}}{T_{1}}=\dfrac{p_{2}V_{2}}{T_{2}}\quad 即\quad \dfrac{pV}{T}=C")
h.formula(r"d=\sqrt[3]{\dfrac{6V_{0}}{π}}")
h.formula(r"η=1-\dfrac{Q_{放}}{Q_{吸}}<1")        # 中文 subscripts are fine
```

### Why not real equation objects?

OMML/MathType equations are stored as binary/XML objects that (a) do not come
through plain-text extraction (you lose the numbers — see `extract_docx.py`) and
(b) render inconsistently across WPS versions. Run-level super/subscript + linear
fractions is plain character formatting that every editor supports identically.
That reliability is the whole reason this skill exists, so always route formulas
through the builder rather than hand-rolling OMML.

## Layout tips

- A4 content width is ~16.6 cm. Keep `sum(widths)` ≤ 16.6 for tables, and image
  `width_cm` ≤ ~13 for full-width figures, ~5 for small diagrams.
- One `h1` per 专题, followed by `page_break()` before the next 专题.
- For a student edition, simply omit every `solution(...)` call (and set
  `edition=""` or `edition="学生版"`).
