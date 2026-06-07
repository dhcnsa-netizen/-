# -*- coding: utf-8 -*-
r"""
handout_builder.py — A reusable python-docx toolkit for building beautified
Chinese exam-review handouts (复习讲义) with WPS/Word-compatible formulas.

Why this exists
---------------
Generating a polished handout by hand with python-docx is repetitive and easy to
get wrong in two specific ways:

1. Formulas. python-docx has no friendly math API, and OMML/MathType objects do
   not survive plain-text extraction (they show up as garbage). The robust way to
   get formulas that render identically in WPS and MS Word is to use ordinary
   run-level superscript/subscript plus linearized fractions/roots. This module
   ships a tiny LaTeX-ish converter (`\\dfrac`, `\\sqrt`, `_{}`, `^{}`, `\\quad`...)
   so you can write formulas naturally and they come out correct everywhere.

2. Styling. Commercial handouts use colored topic banners, section rules, shaded
   callout boxes (高频考点 / 易错警示), problem cards, solution boxes, zebra tables,
   a page border, a TOC field, and page numbers. Those are all fiddly XML. They
   are wrapped here as one-line methods.

Usage
-----
    from handout_builder import Handout
    h = Handout(title="高二物理热学专题", edition="教师版·含解析",
                topics=["专题一 ...", "专题二 ..."], image_dir="img")
    h.cover()
    h.h1("专题一　分子动理论")
    h.h2("一、核心知识梳理")
    h.h3("1. 分子大小")
    h.text("分子直径数量级约为 10⁻¹⁰ m。")
    h.formula_box(r"N_{A}=6.02×10^{23}\ mol^{-1}")
    h.callout("【高频考点】", "油膜法 d=V/S 是高频实验。", kind="hot")
    h.example(1, "分子力与浸润")
    h.problem([("t", "3．(...)如图...（　　）"), ("img", "image1.jpeg", 5.0),
               ("t", "A．... B．...")])
    h.solution("B", [("t", "A．...错；B．...对。故选B。")])
    h.page_break()
    h.save("out.docx")

All colors/sizes are attributes on the Handout instance so a caller can re-theme
without editing this file.
"""
import os
import re
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH as ALIGN
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# --------------------------------------------------------------------------- #
# LaTeX-ish -> linear text. Keeps _{} and ^{} for run-level sub/superscript.   #
# --------------------------------------------------------------------------- #
def _read_arg(s, i):
    n = len(s)
    while i < n and s[i] == ' ':
        i += 1
    if i >= n:
        return '', i
    if s[i] == '{':
        depth = 0
        j = i
        while j < n:
            if s[j] == '{':
                depth += 1
            elif s[j] == '}':
                depth -= 1
                if depth == 0:
                    return s[i + 1:j], j + 1
            j += 1
        return s[i + 1:], n
    return s[i], i + 1


def _needs_paren(t):
    return any(c in t for c in '+-=×·/ ')


def latex_to_linear(s):
    """Convert a small LaTeX subset to linear text that renders in WPS & Word.

    Supported: \\dfrac/\\frac/\\tfrac{a}{b}, \\sqrt[n]{x}, \\quad, \\qquad,
    escaped space, \\%. Everything else (including _{} and ^{}) is passed through
    untouched so `render_math` can turn it into real sub/superscript runs.
    """
    out = []
    i = 0
    n = len(s)
    while i < n:
        if s.startswith('\\dfrac', i) or s.startswith('\\tfrac', i) or s.startswith('\\frac', i):
            i += 6 if (s.startswith('\\dfrac', i) or s.startswith('\\tfrac', i)) else 5
            num, i = _read_arg(s, i)
            den, i = _read_arg(s, i)
            num, den = latex_to_linear(num), latex_to_linear(den)
            if _needs_paren(num):
                num = '(' + num + ')'
            if _needs_paren(den):
                den = '(' + den + ')'
            out.append(num + '/' + den)
        elif s.startswith('\\sqrt', i):
            i += 5
            deg = None
            if i < n and s[i] == '[':
                j = s.index(']', i)
                deg = s[i + 1:j]
                i = j + 1
            rad, i = _read_arg(s, i)
            inner = latex_to_linear(rad)
            if deg == '3':
                out.append('∛(' + inner + ')')
            elif deg is None or deg == '2':
                out.append('√(' + inner + ')')
            else:
                out.append('(' + inner + ')^{1/' + deg + '}')
        elif s.startswith('\\qquad', i):
            out.append('      '); i += 6
        elif s.startswith('\\quad', i):
            out.append('   '); i += 5
        elif s.startswith('\\ ', i):
            out.append(' '); i += 2
        elif s.startswith('\\%', i):
            out.append('%'); i += 2
        elif s[i] == '\\':
            i += 1  # drop stray backslash
        else:
            out.append(s[i]); i += 1
    return ''.join(out)


_TOK_RE = re.compile(r'(_\{[^}]*\}|\^\{[^}]*\}|.)', re.S)


class Handout:
    """Builds one handout document. Re-theme via the color/font attributes."""

    def __init__(self, title="复习讲义", subtitle="", edition="", topics=None,
                 image_dir=".", body_font="宋体", head_font="黑体",
                 math_font="Times New Roman"):
        self.title = title
        self.subtitle = subtitle
        self.edition = edition
        self.topics = topics or []
        self.image_dir = image_dir
        self.BODY = body_font
        self.HEAD = head_font
        self.MATH = math_font
        # palette (hex strings for shading; RGB tuples for text)
        self.NAVY = (0x1F, 0x3A, 0x5F)
        self.BLUE = (0x2E, 0x75, 0xB6)
        self.ORANGE = (0xC0, 0x50, 0x00)
        self.GREEN = (0x2E, 0x6B, 0x2E)
        self.WHITE = RGBColor(0xFF, 0xFF, 0xFF)

        self.doc = Document()
        self._setup_page()
        self._setup_styles()
        self.content_w = (21.0 - 2 * 2.2)  # A4 width minus margins, in cm

    # ---- setup -------------------------------------------------------------
    def _set_ea(self, run, name=None):
        name = name or self.BODY
        run.font.name = name
        rpr = run._element.get_or_add_rPr()
        rf = rpr.find(qn('w:rFonts'))
        if rf is None:
            rf = OxmlElement('w:rFonts'); rpr.append(rf)
        rf.set(qn('w:ascii'), name); rf.set(qn('w:hAnsi'), name); rf.set(qn('w:eastAsia'), name)

    def _setup_page(self):
        sec = self.doc.sections[0]
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.2)
        # double page border
        pgB = OxmlElement('w:pgBorders'); pgB.set(qn('w:offsetFrom'), 'page')
        for edge in ('top', 'left', 'bottom', 'right'):
            b = OxmlElement('w:' + edge)
            b.set(qn('w:val'), 'double'); b.set(qn('w:sz'), '6')
            b.set(qn('w:space'), '20'); b.set(qn('w:color'), '1F3A5F')
            pgB.append(b)
        sec._sectPr.append(pgB)
        # footer page number
        fp = sec.footer.paragraphs[0]; fp.alignment = ALIGN.CENTER
        fp.add_run("— ")
        run = fp.add_run()
        f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
        it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = 'PAGE'
        f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'end')
        for e in (f1, it, f2):
            run._element.append(e)
        fp.add_run(" —")
        for r in fp.runs:
            self._set_ea(r, self.BODY); r.font.size = Pt(9); r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
        self.sec = sec

    def _style_heading(self, name, size, color):
        st = self.doc.styles[name]
        st.font.size = Pt(size); st.font.bold = True
        st.font.color.rgb = RGBColor(*color); st.font.name = self.HEAD
        rpr = st.element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
        if rf is None:
            rf = OxmlElement('w:rFonts'); rpr.append(rf)
        rf.set(qn('w:ascii'), self.HEAD); rf.set(qn('w:hAnsi'), self.HEAD); rf.set(qn('w:eastAsia'), self.HEAD)

    def _setup_styles(self):
        ns = self.doc.styles['Normal']
        ns.font.size = Pt(10.5); ns.font.name = self.BODY
        r = ns.element.get_or_add_rPr(); rf = r.find(qn('w:rFonts'))
        if rf is None:
            rf = OxmlElement('w:rFonts'); r.append(rf)
        rf.set(qn('w:ascii'), self.MATH); rf.set(qn('w:hAnsi'), self.MATH); rf.set(qn('w:eastAsia'), self.BODY)
        ns.paragraph_format.line_spacing = 1.15
        self._style_heading('Heading 1', 15, self.NAVY)
        self._style_heading('Heading 2', 13, (0xFF, 0xFF, 0xFF))
        self._style_heading('Heading 3', 12, self.BLUE)

    # ---- low-level helpers -------------------------------------------------
    def _shade_para(self, p, fill):
        pPr = p._p.get_or_add_pPr(); shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill)
        pPr.append(shd)

    def _bottom_border(self, p, color='9DC3E6', sz=6):
        pPr = p._p.get_or_add_pPr(); pBdr = OxmlElement('w:pBdr')
        b = OxmlElement('w:bottom')
        b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), str(sz)); b.set(qn('w:space'), '2'); b.set(qn('w:color'), color)
        pBdr.append(b); pPr.append(pBdr)

    def _runs(self, p, s, size):
        """Render text with _{} ^{} markers into sub/superscript runs."""
        for tok in _TOK_RE.findall(s):
            if tok.startswith('_{'):
                r = p.add_run(tok[2:-1]); r.font.subscript = True
            elif tok.startswith('^{'):
                r = p.add_run(tok[2:-1]); r.font.superscript = True
            else:
                r = p.add_run(tok)
            self._set_ea(r, self.BODY); r.font.size = Pt(size)

    def _render_math(self, p, s):
        for tok in _TOK_RE.findall(latex_to_linear(s)):
            if tok.startswith('_{'):
                r = p.add_run(tok[2:-1]); r.font.subscript = True
            elif tok.startswith('^{'):
                r = p.add_run(tok[2:-1]); r.font.superscript = True
            else:
                r = p.add_run(tok)
                if tok.isascii() and tok.isalpha():
                    r.italic = True
            r.font.size = Pt(11)
            rpr = r._element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
            if rf is None:
                rf = OxmlElement('w:rFonts'); rpr.append(rf)
            rf.set(qn('w:ascii'), self.MATH); rf.set(qn('w:hAnsi'), self.MATH); rf.set(qn('w:eastAsia'), self.BODY)

    def _cell_shade(self, cell, fill):
        tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill)
        tcPr.append(shd)

    def _cell_borders(self, cell, color='9DC3E6', left_accent=None):
        tcPr = cell._tc.get_or_add_tcPr(); tcB = OxmlElement('w:tcBorders')
        for edge in ('top', 'left', 'bottom', 'right'):
            b = OxmlElement('w:' + edge); b.set(qn('w:val'), 'single')
            if left_accent and edge == 'left':
                b.set(qn('w:sz'), '30'); b.set(qn('w:color'), left_accent)
            else:
                b.set(qn('w:sz'), '6'); b.set(qn('w:color'), color)
            b.set(qn('w:space'), '0'); tcB.append(b)
        tcPr.append(tcB)

    def _cell_margins(self, cell, m=130):
        tcPr = cell._tc.get_or_add_tcPr(); tcMar = OxmlElement('w:tcMar')
        for e in ('top', 'start', 'bottom', 'end'):
            x = OxmlElement('w:' + e); x.set(qn('w:w'), str(m)); x.set(qn('w:type'), 'dxa'); tcMar.append(x)
        tcPr.append(tcMar)

    def _table_width(self, t, cm):
        t.allow_autofit = False
        tblPr = t._tbl.tblPr; tblW = tblPr.find(qn('w:tblW'))
        if tblW is None:
            tblW = OxmlElement('w:tblW'); tblPr.append(tblW)
        tblW.set(qn('w:type'), 'dxa'); tblW.set(qn('w:w'), str(int(cm * 567)))

    def _box(self, fill, border='9DC3E6', accent=None, width=None):
        width = width or self.content_w
        t = self.doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.CENTER
        self._table_width(t, width)
        cell = t.cell(0, 0); cell.width = Cm(width)
        self._cell_shade(cell, fill); self._cell_borders(cell, border, left_accent=accent); self._cell_margins(cell, 130)
        return cell

    def _del_empty_lead(self, cell):
        ps = cell.paragraphs
        if len(ps) > 1 and not ps[0].text.strip() and not ps[0]._p.findall(qn('w:drawing')):
            ps[0]._p.getparent().remove(ps[0]._p)

    def _spacer(self, pt=4):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.line_spacing = Pt(pt)

    # ---- public content API ------------------------------------------------
    def text(self, s, bold_lead=None, size=10.5, container=None, align=None,
             space_after=3, color=None):
        c = container or self.doc
        p = c.add_paragraph(); p.paragraph_format.space_after = Pt(space_after)
        if align:
            p.alignment = align
        if bold_lead:
            r = p.add_run(bold_lead); r.bold = True; self._set_ea(r, self.BODY); r.font.size = Pt(size)
            if color:
                r.font.color.rgb = RGBColor(*color)
        self._runs(p, s, size)
        return p

    def bullet(self, s, lead=None, container=None):
        c = container or self.doc
        p = c.add_paragraph(style='List Bullet'); p.paragraph_format.space_after = Pt(2)
        if lead:
            r = p.add_run(lead); r.bold = True; self._set_ea(r, self.BODY); r.font.color.rgb = RGBColor(*self.NAVY)
        self._runs(p, s, 10.5)
        return p

    def formula(self, s, center=True, container=None):
        c = container or self.doc
        p = c.add_paragraph(); p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(2)
        if center:
            p.alignment = ALIGN.CENTER
        self._render_math(p, s)
        return p

    def formula_box(self, s):
        cell = self._box('FFF6E0', 'F0C060')
        self.formula(s, container=cell)
        self._del_empty_lead(cell); self._spacer()

    def image(self, name, width_cm, container=None):
        c = container or self.doc
        p = c.add_paragraph(); p.alignment = ALIGN.CENTER; p.paragraph_format.space_after = Pt(3)
        path = name if os.path.isabs(name) else os.path.join(self.image_dir, name)
        if os.path.exists(path):
            p.add_run().add_picture(path, width=Cm(width_cm))
        else:
            r = p.add_run("［插图缺失：%s］" % name); r.font.color.rgb = RGBColor(0xB0, 0xB0, 0xB0); self._set_ea(r)
        return p

    def h1(self, title):
        p = self.doc.add_heading('', level=1); p.alignment = ALIGN.CENTER
        self._shade_para(p, '1F3A5F')
        p.paragraph_format.space_before = Pt(10); p.paragraph_format.space_after = Pt(8)
        r = p.add_run("  " + title + "  "); r.bold = True; r.font.size = Pt(15); r.font.color.rgb = self.WHITE
        self._set_ea(r, self.HEAD)

    def h2(self, title):
        p = self.doc.add_heading('', level=2); self._shade_para(p, '2E75B6')
        p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(6)
        r = p.add_run("  " + title); r.bold = True; r.font.size = Pt(12.5); r.font.color.rgb = self.WHITE
        self._set_ea(r, self.HEAD)

    def h3(self, title):
        p = self.doc.add_heading('', level=3)
        p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(3)
        self._bottom_border(p, '9DC3E6', 6)
        r = p.add_run("▎" + title); r.bold = True; r.font.size = Pt(11.5); r.font.color.rgb = RGBColor(*self.BLUE)
        self._set_ea(r, self.HEAD)

    def table(self, headers, rows, widths):
        t = self.doc.add_table(rows=1, cols=len(headers)); t.style = 'Table Grid'
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        self._table_width(t, sum(widths))
        hdr = t.rows[0].cells
        for i, htxt in enumerate(headers):
            hdr[i].width = Cm(widths[i]); hdr[i].text = ''
            p = hdr[i].paragraphs[0]; p.alignment = ALIGN.CENTER
            r = p.add_run(htxt); r.bold = True; self._set_ea(r, self.BODY); r.font.size = Pt(10); r.font.color.rgb = self.WHITE
            self._cell_shade(hdr[i], '2E75B6')
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            for i, val in enumerate(row):
                cells[i].width = Cm(widths[i]); cells[i].text = ''
                self._runs(cells[i].paragraphs[0], val, 9.5)
                if ri % 2 == 1:
                    self._cell_shade(cells[i], 'EAF2FB')
        self._spacer()
        return t

    def callout(self, label, text, kind='hot'):
        """kind='hot' -> 高频考点 (blue); kind='warn' -> 易错警示 (red)."""
        if kind == 'hot':
            fill, accent, lab = 'DEEAF6', '2E75B6', self.NAVY
        else:
            fill, accent, lab = 'FBE4E4', 'C00000', (0xA5, 0x1C, 0x1C)
        cell = self._box(fill, accent, accent=accent)
        p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(label); r.bold = True; r.font.color.rgb = RGBColor(*lab); self._set_ea(r, self.BODY); r.font.size = Pt(10.5)
        self._runs(p, "  " + text, 10.5)
        self._spacer()

    def example(self, n, topic):
        """Orange '【例n】 【考查考点】...' line above a problem card."""
        p = self.doc.add_paragraph(); p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(2)
        r = p.add_run("【例%d】" % n); r.bold = True; r.font.size = Pt(11); r.font.color.rgb = RGBColor(*self.ORANGE)
        self._set_ea(r, self.HEAD)
        r2 = p.add_run("　【考查考点】" + topic); r2.font.size = Pt(9.5); r2.font.color.rgb = RGBColor(0x70, 0x70, 0x70)
        self._set_ea(r2, self.BODY)

    def problem(self, items):
        """Light-blue problem card. items: list of ('t', text) | ('img', name, width_cm)."""
        cell = self._box('F4F8FC', '9DC3E6')
        for it in items:
            if it[0] == 't':
                self.text(it[1], container=cell)
            elif it[0] == 'img':
                self.image(it[1], it[2], container=cell)
        self._del_empty_lead(cell); self._spacer()

    def solution(self, answer, details):
        """Green solution box.
        details: list of ('t', text) | ('f', formula) | ('b', bold_lead, text)."""
        cell = self._box('EAF7EE', '70AD47', accent='70AD47')
        p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(2)
        r = p.add_run("【答案】"); r.bold = True; r.font.color.rgb = RGBColor(*self.GREEN); self._set_ea(r, self.BODY); r.font.size = Pt(10.5)
        self._runs(p, answer, 10.5)
        ph = cell.add_paragraph(); ph.paragraph_format.space_after = Pt(2)
        r = ph.add_run("【详解】"); r.bold = True; r.font.color.rgb = RGBColor(*self.GREEN); self._set_ea(r, self.BODY); r.font.size = Pt(10.5)
        for it in details:
            if it[0] == 't':
                self.text(it[1], container=cell)
            elif it[0] == 'f':
                self.formula(it[1], container=cell)
            elif it[0] == 'b':
                self.text(it[2], container=cell, bold_lead=it[1])
        self._del_empty_lead(cell); self._spacer()

    def toc(self):
        p = self.doc.add_paragraph(); run = p.add_run()
        f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
        it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = 'TOC \\o "1-2" \\h \\z \\u'
        f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'separate')
        tt = OxmlElement('w:t'); tt.text = '（在 WPS/Word 中右键此处 → “更新域” 生成带页码目录）'
        f3 = OxmlElement('w:fldChar'); f3.set(qn('w:fldCharType'), 'end')
        for e in (f1, it, f2, tt, f3):
            run._element.append(e)

    def cover(self):
        self.doc.add_paragraph().paragraph_format.space_before = Pt(50)
        for line, sz in [(self.title, 27)]:
            p = self.doc.add_paragraph(); p.alignment = ALIGN.CENTER
            r = p.add_run(line); r.bold = True; r.font.size = Pt(sz); r.font.color.rgb = RGBColor(*self.NAVY)
            self._set_ea(r, self.HEAD)
        if self.edition:
            p = self.doc.add_paragraph(); p.alignment = ALIGN.CENTER; p.paragraph_format.space_before = Pt(6)
            r = p.add_run("— " + self.edition + " —"); r.bold = True; r.font.size = Pt(15); r.font.color.rgb = RGBColor(*self.ORANGE)
            self._set_ea(r, self.HEAD)
        if self.subtitle:
            p = self.doc.add_paragraph(); p.alignment = ALIGN.CENTER; p.paragraph_format.space_before = Pt(12)
            r = p.add_run(self.subtitle); r.font.size = Pt(14); r.font.color.rgb = RGBColor(0x40, 0x40, 0x40)
            self._set_ea(r, self.BODY)
        if self.topics:
            cell = self._box('F4F8FC', '2E75B6')
            for line in self.topics:
                pp = cell.add_paragraph(); pp.alignment = ALIGN.CENTER; pp.paragraph_format.space_after = Pt(2)
                rr = pp.add_run(line); rr.font.size = Pt(12); rr.bold = True; rr.font.color.rgb = RGBColor(*self.NAVY)
                self._set_ea(rr, self.BODY)
            self._del_empty_lead(cell)
        self.doc.add_paragraph().paragraph_format.space_before = Pt(16)
        self.h2("目　录"); self.toc()
        self.page_break()

    def page_break(self):
        self.doc.add_page_break()

    def save(self, path):
        out_dir = os.path.dirname(os.path.abspath(path))
        os.makedirs(out_dir, exist_ok=True)
        self.doc.save(path)
        return path
