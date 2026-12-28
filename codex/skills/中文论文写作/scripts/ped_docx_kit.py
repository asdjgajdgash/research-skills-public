# -*- coding: utf-8 -*-
"""
《石油勘探与开发》（中文版）通用 Word (.docx) 排版与 7 项 OOXML 自检工具库：
  - 默认单栏投稿体例（sections=1, cols=1），可选双栏终排模式（columns=2）。
  - 原生 Word OMML 数学公式引擎（严格执行 GB/T 3102.11：变量及小写希腊字母斜体 m:sty="i"、
    矢量/矩阵粗斜体 m:sty="bi"、函数名/常数/说明下标正体 m:sty="p"）。
  - 内置双语题注三线表（支持复合分组表头与表注）、双语题注插图、篇尾符号注释、
    GB/T 7714—2015 中英文对照参考文献以及 7 项硬性 OOXML 自动核验函数。
"""
from __future__ import annotations

from pathlib import Path
import re
import zipfile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

UPRIGHT_CMDS = {
    "cos": "cos", "sin": "sin", "tan": "tan", "arcsin": "arcsin", "arccos": "arccos",
    "arctan": "arctan", "atan2": "atan2", "exp": "exp", "ln": "ln", "log": "log",
    "diag": "diag", "chol": "chol", "Arc": "Arc", "min": "min", "max": "max",
    "arg": "arg", "det": "det", "tr": "tr", "rank": "rank",
    "quad": "\u2003", "qquad": "\u2003\u2003", "cup": "∪", "bigcup": "⋃", "cap": "∩",
    "le": "≤", "ge": "≥", "ne": "≠", "pm": "±", "mp": "∓", "cdot": "·", "times": "×",
    "Delta": "Δ", "Sigma": "Σ", "Lambda": "Λ", "Gamma": "Γ", "Theta": "Θ", "Phi": "Φ",
    "Psi": "Ψ", "pi": "π", "nabla": "∇",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆",
    "approx": "≈", "equiv": "≡", "propto": "∝", "infty": "∞", "partial": "∂",
    "sum": "∑", "prod": "∏", "int": "∫", "oint": "∮",
    "Vert": "‖", "top": "T", "circ": "°", "prime": "′", "to": "→", "rightarrow": "→",
}

ITALIC_GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "varepsilon": "ε", "epsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "rho": "ρ", "varrho": "ϱ",
    "sigma": "σ", "tau": "τ", "upsilon": "υ", "phi": "φ", "varphi": "φ", "chi": "χ",
    "psi": "ψ", "omega": "ω", "ell": "ℓ",
}

BOLD_CAP_GREEK = {"Omega": "Ω", "Pi": "Π", "Sigma": "Σ", "Lambda": "Λ", "Gamma": "Γ", "Phi": "Φ", "Psi": "Ψ"}
CAL_MAP = {
    "A": "𝒜", "B": "ℬ", "C": "𝒞", "D": "𝒟", "E": "ℰ", "F": "ℱ", "G": "𝒢", "H": "ℋ",
    "I": "ℐ", "J": "𝒥", "K": "𝒦", "L": "ℒ", "M": "ℳ", "N": "𝒩", "O": "𝒪", "P": "𝒫",
    "Q": "𝒬", "R": "ℛ", "S": "𝒮", "T": "𝒯", "U": "𝒰", "V": "𝒱", "W": "𝒲", "X": "𝒳",
    "Y": "𝒴", "Z": "𝒵",
}


def el(tag: str, **attrs):
    obj = OxmlElement(tag)
    for k, v in attrs.items():
        obj.set(qn(k.replace("_", ":", 1)), str(v))
    return obj


def math_run(token: str, font_style: str = "p", size_pt: float = 10.0):
    rr = el("m:r")
    mpr = el("m:rPr")
    mpr.append(el("m:sty", m_val=font_style))
    rr.append(mpr)
    wpr = el("w:rPr")
    wpr.append(el("w:rFonts", w_ascii="Cambria Math", w_hAnsi="Cambria Math"))
    half_pt = str(int(round(size_pt * 2)))
    wpr.append(el("w:sz", w_val=half_pt))
    wpr.append(el("w:szCs", w_val=half_pt))
    rr.append(wpr)
    t = el("m:t")
    if token.strip() != token:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = token
    rr.append(t)
    return rr


class MathBuilder:
    def __init__(self, s: str, size_pt: float = 10.0):
        self.s, self.i, self.sz = s, 0, size_pt

    def group(self, sty=None):
        if self.i < len(self.s) and self.s[self.i] == "{":
            self.i += 1
            elems = self.seq(sty, True)
            if self.i < len(self.s) and self.s[self.i] == "}":
                self.i += 1
            return elems
        return self.atom(sty)

    def atom(self, sty):
        ch = self.s[self.i]
        self.i += 1
        if ch == "\\":
            m = re.match(r"[A-Za-z]+", self.s[self.i:])
            if not m:
                ch2 = self.s[self.i]
                self.i += 1
                sp_map = {",": "\u2009", ";": "\u2005", ":": "\u2005", "!": ""}
                return [math_run(sp_map.get(ch2, ch2), "p", self.sz)]
            name = m.group()
            self.i += len(name)
            if name in {"left", "right"}:
                return []
            if name in {"vec", "bm", "boldsymbol"}:
                return self.group("bi")
            if name in {"rm", "text", "mathrm", "operatorname"}:
                return self.group("p")
            if name == "mathcal":
                if self.i < len(self.s) and self.s[self.i] == "{":
                    self.i += 1
                    c_end = self.s.find("}", self.i)
                    inner = self.s[self.i:c_end] if c_end >= 0 else self.s[self.i]
                    self.i = (c_end + 1) if c_end >= 0 else len(self.s)
                else:
                    inner = self.s[self.i] if self.i < len(self.s) else ""
                    self.i += 1
                return [math_run("".join(CAL_MAP.get(c, c) for c in inner), "p", self.sz)]
            if name == "frac":
                fr = el("m:f")
                n = el("m:num"); n.extend(self.group(sty))
                dn = el("m:den"); dn.extend(self.group(sty))
                fr.extend([n, dn])
                return [fr]
            if name == "sqrt":
                rad = el("m:rad")
                rpr = el("m:radPr"); rpr.append(el("m:degHide", m_val="1"))
                rad.append(rpr)
                rad.append(el("m:deg"))
                e = el("m:e"); e.extend(self.group(sty)); rad.append(e)
                return [rad]
            if name in {"hat", "tilde", "bar", "dot"}:
                acc = el("m:acc")
                chr_map = {"hat": "\u0302", "tilde": "\u0303", "bar": "\u0304", "dot": "\u0307"}
                apr = el("m:accPr"); apr.append(el("m:chr", m_val=chr_map[name]))
                acc.append(apr)
                e = el("m:e"); e.extend(self.group(sty)); acc.append(e)
                return [acc]
            if name in ITALIC_GREEK:
                return [math_run(ITALIC_GREEK[name], sty or "i", self.sz)]
            if name in BOLD_CAP_GREEK:
                return [math_run(BOLD_CAP_GREEK[name], sty or "p", self.sz)]
            return [math_run(UPRIGHT_CMDS.get(name, name), "p", self.sz)]
        if ch == "{":
            self.i -= 1
            return self.group(sty)
        if ch == "'":
            return [math_run("′", "p", self.sz)]
        return [math_run(ch, sty or ("i" if ch.isalpha() else "p"), self.sz)]

    def seq(self, sty=None, closing: bool = False):
        out = []
        while self.i < len(self.s) and not (closing and self.s[self.i] == "}"):
            item = self.atom(sty)
            low, high = None, None
            while self.i < len(self.s) and self.s[self.i] in "_^":
                op = self.s[self.i]
                self.i += 1
                if op == "_":
                    low = self.group(None)
                else:
                    high = self.group(None)
            if low is not None or high is not None:
                tag = "m:sSubSup" if (low is not None and high is not None) else ("m:sSub" if low is not None else "m:sSup")
                node = el(tag)
                base = el("m:e"); base.extend(item); node.append(base)
                if low is not None:
                    sub = el("m:sub"); sub.extend(low); node.append(sub)
                if high is not None:
                    sup = el("m:sup"); sup.extend(high); node.append(sup)
                item = [node]
            out.extend(item)
        return out


def native_math(s: str, size_pt: float = 10.0):
    node = el("m:oMath")
    node.extend(MathBuilder(s, size_pt).seq())
    return node


def _add_bib_ref_field(p, ref_num: int, *, superscript: bool = True) -> None:
    """Insert a genuine Word REF cross-reference field pointing to bookmark _Ref_Bib_{ref_num}."""
    def _mk_run():
        r = p.add_run()
        if superscript:
            r.font.superscript = True
        return r

    r_begin = _mk_run()
    r_begin._r.append(el("w:fldChar", w_fldCharType="begin"))

    r_instr = _mk_run()
    instr = el("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f" REF _Ref_Bib_{ref_num} \\h "
    r_instr._r.append(instr)

    r_sep = _mk_run()
    r_sep._r.append(el("w:fldChar", w_fldCharType="separate"))

    r_val = _mk_run()
    r_val.text = str(ref_num)

    r_end = _mk_run()
    r_end._r.append(el("w:fldChar", w_fldCharType="end"))


def _add_citation_group(p, inner: str, *, superscript: bool = True, use_xref: bool = True) -> None:
    """Render [k], [a-b], or [a,b] using Word REF cross-reference fields (default) or plain text."""
    def _lit(s: str):
        r = p.add_run(s)
        if superscript:
            r.font.superscript = True

    if not use_xref:
        _lit(f"[{inner}]")
        return

    _lit("[")
    for pi, part in enumerate(inner.split(",")):
        if pi > 0:
            _lit(",")
        part = part.strip()
        if "-" in part or "–" in part:
            sep = "–" if "–" in part else "-"
            a, b = part.split(sep, 1)
            _add_bib_ref_field(p, int(a.strip()), superscript=superscript)
            _lit("-")
            _add_bib_ref_field(p, int(b.strip()), superscript=superscript)
        else:
            _add_bib_ref_field(p, int(part), superscript=superscript)
    _lit("]")


def add_styled_text(p, text: str, math_sz: float = 10.0, *, use_xref: bool = True) -> None:
    """Parse inline {{LaTeX}} OMML math, ^^[1-2] superscript citations, and @@[15] inline citations (Word REF cross-refs by default)."""
    text = str(text)
    start, n = 0, len(text)
    while start < n:
        i_math = text.find("{{", start)
        i_sup = text.find("^^[", start)
        i_inl = text.find("@@[", start)
        cands = [x for x in (i_math, i_sup, i_inl) if x >= 0]
        if not cands:
            p.add_run(text[start:])
            break
        nxt = min(cands)
        if nxt > start:
            p.add_run(text[start:nxt])
        if nxt in (i_sup, i_inl):
            is_sup = (nxt == i_sup)
            end_s = text.find("]", nxt + 3)
            if end_s < 0:
                p.add_run(text[nxt:])
                break
            _add_citation_group(p, text[nxt + 3:end_s], superscript=is_sup, use_xref=use_xref)
            start = end_s + 1
        else:
            i, depth, end = nxt + 2, 0, -1
            while i < n:
                if text[i] == "\\" and i + 1 < n:
                    i += 2
                    continue
                if text[i] == "{":
                    depth += 1
                    i += 1
                elif text[i] == "}":
                    if depth == 0 and i + 1 < n and text[i + 1] == "}":
                        end = i
                        break
                    depth = max(0, depth - 1)
                    i += 1
                else:
                    i += 1
            if end < 0:
                p.add_run(text[nxt:])
                break
            p._p.append(native_math(text[nxt + 2:end], size_pt=math_sz))
            start = end + 2


def apply_font(style, cn_font: str, en_font: str, size: float, bold: bool = False, color: str = "111111") -> None:
    style.font.name = en_font
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string(color)
    rfonts = style.element.get_or_add_rPr().rFonts
    rfonts.set(qn("w:ascii"), en_font)
    rfonts.set(qn("w:hAnsi"), en_font)
    rfonts.set(qn("w:eastAsia"), cn_font)
    rfonts.set(qn("w:cs"), en_font)
    for k in ("eastAsiaTheme", "asciiTheme", "hAnsiTheme", "cstheme"):
        rfonts.attrib.pop(qn(f"w:{k}"), None)


def configure_section(sec, cols: int = 1) -> None:
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(2.1)
    sec.left_margin, sec.right_margin = Cm(1.85), Cm(1.85)
    sectPr = sec._sectPr
    cols_el = sectPr.find(qn("w:cols"))
    if cols_el is None:
        cols_el = el("w:cols")
        sectPr.append(cols_el)
    cols_el.set(qn("w:num"), str(cols))
    if cols > 1:
        cols_el.set(qn("w:space"), "397")
    cols_el.set(qn("w:equalWidth"), "1")


def setup_ped_doc(columns: int = 1) -> Document:
    """Create a 《石油勘探与开发》 Chinese manuscript (default single-column)."""
    doc = Document()
    doc._ped_columns = columns
    configure_section(doc.sections[0], cols=1)

    is_2col = (columns == 2)
    styles_spec = [
        ("Normal", "宋体", "Times New Roman", 10.0 if is_2col else 10.5, False),
        ("PED Title CN", "黑体", "Times New Roman", 20.0, True),
        ("PED Author CN", "仿宋", "Times New Roman", 13.5 if is_2col else 14.0, False),
        ("PED Affil CN", "宋体", "Times New Roman", 8.5 if is_2col else 9.0, False),
        ("PED Abs CN", "仿宋", "Times New Roman", 9.0 if is_2col else 9.5, False),
        ("PED Kw CN", "楷体", "Times New Roman", 9.0 if is_2col else 9.5, False),
        ("PED Meta CN", "宋体", "Times New Roman", 8.5 if is_2col else 9.0, False),
        ("PED Title EN", "Times New Roman", "Times New Roman", 13.0, True),
        ("PED Author EN", "Times New Roman", "Times New Roman", 9.0 if is_2col else 9.5, False),
        ("PED Abs EN", "Times New Roman", "Times New Roman", 8.5 if is_2col else 9.0, False),
        ("Heading 1", "黑体", "Times New Roman", 12.5 if is_2col else 13.5, True),
        ("Heading 2", "黑体", "Times New Roman", 10.0 if is_2col else 10.5, True),
        ("PED Cap CN", "黑体", "Times New Roman", 8.5 if is_2col else 9.0, True),
        ("PED Cap EN", "Times New Roman", "Times New Roman", 8.5 if is_2col else 9.0, True),
        ("Table Text", "宋体", "Times New Roman", 8.0 if is_2col else 8.5, False),
        ("Table Note", "宋体", "Times New Roman", 7.5 if is_2col else 8.0, False),
        ("Symbol Text", "宋体", "Times New Roman", 8.5 if is_2col else 9.0, False),
        ("Ref Text", "宋体", "Times New Roman", 8.0 if is_2col else 8.5, False),
    ]
    for name, cn_f, en_f, sz, bd in styles_spec:
        if name not in doc.styles:
            doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s = doc.styles[name]
        apply_font(s, cn_f, en_f, sz, bd)
        pf = s.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2 if is_2col else 3)
        pf.line_spacing = 1.12 if is_2col else 1.22
        pf.first_line_indent = Cm(0)
        if name == "Normal":
            pf.first_line_indent = Cm(0.70 if is_2col else 0.74)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.widow_control = True
        elif name == "PED Abs CN":
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(13.0 if is_2col else 14.0)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif name == "PED Abs EN":
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(11.5 if is_2col else 12.5)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif name == "Heading 1":
            pf.space_before = Pt(8 if is_2col else 10)
            pf.space_after = Pt(3 if is_2col else 4)
            pf.keep_with_next = True
        elif name == "Heading 2":
            pf.space_before = Pt(5 if is_2col else 6)
            pf.space_after = Pt(2 if is_2col else 2.5)
            pf.keep_with_next = True
        elif name == "Table Text":
            pf.space_after = Pt(0.5)
            pf.line_spacing = 1.05 if is_2col else 1.08
        elif name == "Symbol Text":
            pf.space_after = Pt(1.5 if is_2col else 2)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif name == "Ref Text":
            pf.space_after = Pt(1.2 if is_2col else 1.5)
            pf.line_spacing = 1.08 if is_2col else 1.14
            pf.left_indent = Cm(0.60)
            pf.first_line_indent = Cm(-0.60)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    foot = doc.sections[0].footer.paragraphs[0]
    foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    foot._p.append(el("w:fldSimple", w_instr="PAGE"))
    for mode in doc.settings.element.xpath(".//w:compatSetting"):
        if mode.get(qn("w:name")) == "compatibilityMode":
            mode.set(qn("w:val"), "15")
    if doc.settings.element.find(qn("w:updateFields")) is None:
        doc.settings.element.append(el("w:updateFields", w_val="true"))
    return doc


def switch_columns(doc: Document, cols: int) -> None:
    if getattr(doc, "_ped_columns", 1) == 1:
        return
    sec = doc.add_section(WD_SECTION.CONTINUOUS)
    configure_section(sec, cols=cols)


def add_h1(doc: Document, title: str):
    p = doc.add_paragraph(style="Heading 1")
    p.add_run(title)
    return p


def add_h2(doc: Document, title: str):
    p = doc.add_paragraph(style="Heading 2")
    p.add_run(title)
    return p


def add_p(doc: Document, text: str, indent: bool = True, style_name: str = "Normal", math_sz: float = 10.0):
    p = doc.add_paragraph(style=style_name)
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    add_styled_text(p, text, math_sz=math_sz)
    return p


def add_eq(doc: Document, formula: str, num: int | str, full_width: bool = False):
    use_2col = (getattr(doc, "_ped_columns", 1) == 2)
    if use_2col and full_width:
        switch_columns(doc, 1)
    width_cm = 8.30 if (use_2col and not full_width) else 17.30
    math_pt = 9.0 if (use_2col and not full_width) else 10.0
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(width_cm / 2.0), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(width_cm), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    p._p.append(native_math(formula, size_pt=math_pt))
    rnum = p.add_run(f"\t({num})")
    rnum.font.size = Pt(math_pt)
    if use_2col and full_width:
        switch_columns(doc, 2)
    return p


def _set_border(cell, **kwargs) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcB = tcPr.first_child_found_in("w:tcBorders")
    if tcB is None:
        tcB = el("w:tcBorders")
        tcPr.append(tcB)
    for edge in ("top", "bottom", "left", "right"):
        if edge in kwargs:
            tcB.append(el(f"w:{edge}", w_val=kwargs[edge][0], w_sz=kwargs[edge][1], w_space="0", w_color="1A1A1A"))


def _set_margins(cell, top=30, bottom=30, left=45, right=45) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = el("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        tcMar.append(el(f"w:{side}", w_w=str(val), w_type="dxa"))
    tcPr.append(tcMar)


def add_ped_table(
    doc: Document,
    cap_cn: str,
    cap_en: str,
    headers: list[str],
    rows: list[list],
    col_widths_cm: list[float],
    *,
    group_header: list[tuple[str, int]] | None = None,
    note: str | None = None,
):
    switch_columns(doc, 1)
    c1 = doc.add_paragraph(style="PED Cap CN")
    c1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c1.paragraph_format.keep_with_next = True
    c1.paragraph_format.space_before = Pt(4)
    c1.paragraph_format.space_after = Pt(1)
    c1.add_run(cap_cn)

    c2 = doc.add_paragraph(style="PED Cap EN")
    c2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c2.paragraph_format.keep_with_next = True
    c2.paragraph_format.space_after = Pt(2.5)
    c2.add_run(cap_en)

    hdr_rows = 2 if group_header else 1
    tbl = doc.add_table(rows=hdr_rows + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    if group_header:
        col_idx = 0
        for g_label, span in group_header:
            c_start = tbl.cell(0, col_idx)
            if span > 1:
                c_start.merge(tbl.cell(0, col_idx + span - 1))
            c_start.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            _set_margins(c_start, 30, 30, 45, 45)
            p = c_start.paragraphs[0]
            p.style = doc.styles["Table Text"]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(g_label)
            r.bold = True
            for k in range(col_idx, col_idx + span):
                _set_border(
                    tbl.cell(0, k),
                    top=("single", "12"),
                    bottom=("single", "4") if (span > 1 and g_label.strip()) else ("none", "0"),
                    left=("none", "0"),
                    right=("none", "0"),
                )
            col_idx += span

    for j, h in enumerate(headers):
        c = tbl.cell(hdr_rows - 1, j)
        c.width = Cm(col_widths_cm[j])
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        _set_margins(c, 35, 35, 45, 45)
        p = c.paragraphs[0]
        p.style = doc.styles["Table Text"]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(str(h))
        r.bold = True
        _set_border(c, top=("single", "12") if not group_header else ("none", "0"), bottom=("single", "6"), left=("none", "0"), right=("none", "0"))

    for i, row in enumerate(rows):
        last = (i == len(rows) - 1)
        if len(row) == 1:
            c0 = tbl.cell(hdr_rows + i, 0)
            c0.merge(tbl.cell(hdr_rows + i, len(headers) - 1))
            c0.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            _set_margins(c0, 30, 30, 50, 50)
            p = c0.paragraphs[0]
            p.style = doc.styles["Table Text"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(row[0]))
            r.bold = True
            for j in range(len(headers)):
                _set_border(tbl.cell(hdr_rows + i, j), top=("single", "4"), bottom=("single", "4"), left=("none", "0"), right=("none", "0"))
            continue
        for j, v in enumerate(row):
            c = tbl.cell(hdr_rows + i, j)
            c.width = Cm(col_widths_cm[j])
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            _set_margins(c, 28, 28, 45, 45)
            p = c.paragraphs[0]
            p.style = doc.styles["Table Text"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(str(v))
            _set_border(c, top=("none", "0"), bottom=("single", "12") if last else ("none", "0"), left=("none", "0"), right=("none", "0"))

    if note:
        pn = doc.add_paragraph(style="Table Note")
        pn.paragraph_format.space_before = Pt(2)
        pn.paragraph_format.space_after = Pt(4)
        add_styled_text(pn, note, math_sz=8.0)
    switch_columns(doc, 2)


def add_ped_figure(doc: Document, img_path: Path, cap_cn: str, cap_en: str, width_cm: float = 12.6):
    assert img_path.exists(), f"Missing figure image: {img_path}"
    switch_columns(doc, 1)
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(1.5)
    p.add_run().add_picture(str(img_path), width=Cm(width_cm))

    c1 = doc.add_paragraph(style="PED Cap CN")
    c1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c1.paragraph_format.keep_with_next = True
    c1.paragraph_format.space_after = Pt(0.5)
    c1.add_run(cap_cn)

    c2 = doc.add_paragraph(style="PED Cap EN")
    c2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c2.paragraph_format.space_after = Pt(4)
    c2.add_run(cap_en)
    switch_columns(doc, 2)


def add_references(doc: Document, refs: list[tuple[str | int, str, str | None]], *, add_bookmarks: bool = True) -> None:
    """Append GB/T 7714-2015 references with Word bookmarks (_Ref_Bib_k) for native cross-references."""
    add_h1(doc, "参考文献")
    for idx, (num, main_ref, en_ref) in enumerate(refs, 1):
        p = doc.add_paragraph(style="Ref Text")
        m_num = re.search(r"(\d+)", str(num))
        k = int(m_num.group(1)) if m_num else idx
        if add_bookmarks:
            p.add_run("[")
            bm_id = str(100 + k)
            p._p.append(el("w:bookmarkStart", w_id=bm_id, w_name=f"_Ref_Bib_{k}"))
            p.add_run(str(k))
            p._p.append(el("w:bookmarkEnd", w_id=bm_id))
            p.add_run(f"] {main_ref}")
        else:
            p.add_run(f"[{k}] {main_ref}")
        if en_ref:
            p2 = doc.add_paragraph(style="Ref Text")
            p2.paragraph_format.first_line_indent = Cm(0)
            p2.paragraph_format.left_indent = Cm(0.60)
            p2.add_run(en_ref)


def verify_ped_docx(
    path: Path,
    *,
    expected_eqs: int,
    expected_figs: int,
    expected_tbls: int,
    expected_refs: int,
    single_column: bool = True,
    check_xref: bool = True,
    expected_app_eqs: dict[str, int] | None = None,
    extra_banned: list[str] | None = None,
) -> dict:
    """Run all 7 mandatory OOXML, typography, citation-order, cross-reference, and de-coding checks."""
    with zipfile.ZipFile(path, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
        media = [n for n in zf.namelist() if n.startswith("word/media/")]
    ns = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    }
    texts = "".join(root.xpath(".//w:t/text()", namespaces=ns))
    omaths = root.xpath(".//m:oMath", namespaces=ns)
    tables = root.xpath(".//w:tbl", namespaces=ns)
    paras = root.xpath(".//w:body/w:p", namespaces=ns)

    # 1. Zero syntax/template/LaTeX residue
    bad_syntax = ["{{", "}}", "^^[", "@@[", "**", "```", "待补", "待终校", "TODO", "TBD", "\\bm", "\\rm", "\\"]
    found = [tok for tok in bad_syntax if tok in texts]
    assert not found, f"Syntax residue found: {found}"

    # 2. Zero unparsed math commands inside OMML
    m_texts = "".join(root.xpath(".//m:t/text()", namespaces=ns))
    bad_math = [tok for tok in ("\\", "mathcal", "left", "right", "begin", "pmatrix", "circ", "frac", "sqrt", "ell") if tok in m_texts]
    assert not bad_math, f"Unparsed OMML commands found: {bad_math}"

    # 3. OMML font styles (i/bi/p)
    if omaths:
        m_styles = set(root.xpath(".//m:r/m:rPr/m:sty/@m:val", namespaces=ns))
        assert "i" in m_styles and "p" in m_styles, f"Missing OMML styles: {m_styles}"

    # 4. Sequential numbered display equations (1)..(expected_eqs) & optional Appendix equations
    eq_nums = []
    app_eqs: dict[str, list[int]] = {}
    for p in paras:
        if p.xpath(".//m:oMath", namespaces=ns) and p.xpath(".//w:tab", namespaces=ns):
            ptxt = "".join(p.xpath(".//w:t/text()", namespaces=ns))
            m = re.search(r"\((\d+)\)\s*$", ptxt)
            if m:
                eq_nums.append(int(m.group(1)))
            else:
                ma = re.search(r"\(([A-Z])-(\d+)\)\s*$", ptxt)
                if ma:
                    app_eqs.setdefault(ma.group(1), []).append(int(ma.group(2)))
    assert eq_nums == list(range(1, expected_eqs + 1)), f"Equation numbering mismatch: {eq_nums}"
    if expected_app_eqs:
        for letter, count in expected_app_eqs.items():
            got = app_eqs.get(letter, [])
            assert got == list(range(1, count + 1)), f"Appendix {letter} equation mismatch: {got}"

    # 5. Sequential first-appearance citations [1]..[expected_refs] + Word REF cross-reference integrity
    body_text = ""
    for p in paras:
        t = "".join(p.xpath(".//w:t/text()", namespaces=ns))
        if t.strip() == "参考文献":
            break
        body_text += t + "\n"
    seen = []
    for m in re.finditer(r"\[([0-9,\-–]+)\]", body_text):
        for part in m.group(1).split(","):
            if "-" in part or "–" in part:
                a, b = re.split(r"[-–]", part)
                nums = range(int(a), int(b) + 1)
            else:
                nums = [int(part)]
            for k in nums:
                if k not in seen:
                    seen.append(k)
    assert seen == list(range(1, expected_refs + 1)), f"Citation order/coverage mismatch: {seen}"

    bib_bms = sorted(
        [b for b in root.xpath(".//w:bookmarkStart/@w:name", namespaces=ns) if b.startswith("_Ref_Bib_")],
        key=lambda s: int(s.split("_")[-1]),
    )
    instrs = ["".join(el_i.xpath(".//text()")).strip() for el_i in root.xpath(".//w:instrText", namespaces=ns)]
    ref_fields = [s for s in instrs if s.startswith("REF _Ref_Bib_")]
    if check_xref and expected_refs > 0:
        assert bib_bms == [f"_Ref_Bib_{k}" for k in range(1, expected_refs + 1)], f"Bib bookmark mismatch: {bib_bms}"
        assert len(ref_fields) > 0, "Expected Word REF cross-reference fields for citations, found 0"
        bm_set = set(bib_bms)
        for rf in ref_fields:
            m_rf = re.match(r"REF (_Ref_Bib_\d+)\b", rf)
            assert m_rf and m_rf.group(1) in bm_set, f"Broken Word REF cross-reference target: {rf}"

    # 6. De-coding blacklist
    banned = ["Batch A", "Batch B", "DEV/CAL", "SHA-256", "Oracle"] + (extra_banned or [])
    found_code = [tok for tok in banned if tok in texts]
    assert not found_code, f"Banned code jargon found: {found_code}"

    # 7. Layout, required headings, figures, tables & bilingual captions
    secs = root.xpath(".//w:sectPr", namespaces=ns)
    cols_seq = [s.find("w:cols", ns).get(qn("w:num")) for s in secs]
    if single_column:
        assert len(secs) == 1 and cols_seq == ["1"], f"Expected single column, got sections={len(secs)}, cols={cols_seq}"
    for req in ("0 引言", "符号注释", "参考文献"):
        assert req in texts, f"Missing required section: {req}"
    for k in range(1, expected_figs + 1):
        assert f"图 {k}" in texts and f"Fig. {k}" in texts, f"Missing bilingual figure caption {k}"
    for k in range(1, expected_tbls + 1):
        assert f"表 {k}" in texts and f"Table {k}" in texts, f"Missing bilingual table caption {k}"
    assert len(media) == expected_figs, f"Expected {expected_figs} images, got {len(media)}"
    assert len(tables) == expected_tbls, f"Expected {expected_tbls} tables, got {len(tables)}"

    return dict(
        paragraphs=len(paras),
        equations=len(eq_nums),
        appendix_equations={k: len(v) for k, v in app_eqs.items()},
        omath_nodes=len(omaths),
        figures=len(media),
        tables=len(tables),
        citations=len(seen),
        bookmarks=len(bib_bms),
        ref_fields=len(ref_fields),
        sections=len(secs),
        cols=cols_seq,
    )
