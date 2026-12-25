# -*- coding: utf-8 -*-
"""
一页三栏横向板书设计生成器（支持 OMML 分式/根号与三色层级，严格 A4 横向 1 页）
"""
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import closed_loop_builder as clb

RED, BLUE, GRN, GREY = "C00000", "1F5FA8", "2E7D32", "555555"


def shade(cell, fill="E8EEF5"):
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(s)


def borders(tbl, sz="10"):
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{e}")
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), sz); el.set(qn("w:color"), "333333")
        b.append(el)
    tbl._tbl.tblPr.append(b)


def build_board(cfg):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(10.0)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), clb.EA)
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(1.3)
    sec.top_margin = sec.bottom_margin = Cm(0.9)

    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p_top.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(3), 1.05
    clb.write_markup(p_top, f"**板书设计　{cfg['title']}**", size=14.0, bold=True, east_asia="黑体")

    tb = doc.add_table(rows=2, cols=3)
    borders(tb)
    widths = (Cm(8.8), Cm(8.8), Cm(9.5))
    for row in tb.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for c, w in zip(row.cells, widths):
            c.width = w

    for c, col in zip(tb.rows[0].cells, cfg["cols"]):
        shade(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        clb.write_markup(p, f"**{col['head']}**", size=10.8, bold=True, east_asia="黑体")

    STY = {
        "h": dict(color=BLUE, size=10.5, before=3, bold=True, east_asia="黑体"),
        "hred": dict(color=RED, size=10.5, before=3, bold=True, east_asia="黑体"),
        "hgreen": dict(color=GRN, size=10.5, before=3, bold=True, east_asia="黑体"),
        "p": dict(color="000000", size=9.8, before=0),
        "p2": dict(color="000000", size=9.8, before=0, left=0.28),
        "red": dict(color=RED, size=9.8, before=0),
        "red2": dict(color=RED, size=9.8, before=0, left=0.28),
        "green": dict(color=GRN, size=9.8, before=0),
        "small": dict(color=GREY, size=9.2, before=0, left=0.25),
    }

    for c, col in zip(tb.rows[1].cells, cfg["cols"]):
        c._tc.remove(c.paragraphs[0]._p)
        for kind, s in col["items"]:
            o = dict(STY[kind])
            p = c.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = Pt(o.get("before", 0))
            pf.space_after = Pt(1.2)
            pf.line_spacing = 1.08
            if o.get("left"):
                pf.left_indent = Cm(o["left"])
            clb.write_markup(
                p, s,
                size=o["size"],
                bold=o.get("bold", False),
                color=o["color"],
                east_asia=o.get("east_asia")
            )

    out = Path(cfg["out"])
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return str(out)
