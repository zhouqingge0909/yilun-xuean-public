#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
【按需触发专用】生成正反 2 页《教材全面回归与边角扫盲填空（周末作业）》＋ 1 页参考答案
用法：python3 scripts/build_weekend_fill.py <weekend_spec.py 或 weekend_spec.json>
"""
import importlib.util
import json
import sys
from pathlib import Path
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import closed_loop_builder as clb

WK_PRESETS = [
    {"f_sz": 11.0, "f_line": 244, "f_after": 30, "h_before": 52, "b_sz": 10.5, "b_line": 232},
    {"f_sz": 10.7, "f_line": 236, "f_after": 24, "h_before": 40, "b_sz": 10.2, "b_line": 224},
    {"f_sz": 10.4, "f_line": 228, "f_after": 18, "h_before": 30, "b_sz": 9.9,  "b_line": 216},
]


def load_spec(spec_path: Path) -> dict:
    if spec_path.suffix == ".json":
        return json.loads(spec_path.read_text(encoding="utf-8"))
    spec = importlib.util.spec_from_file_location("wk_spec_mod", str(spec_path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.WEEKEND_SPEC


def add_scenario_divider_card(doc, sc: dict, fig_dir: Path, font_sz=10.5, line_sp=230, is_last=False):
    fig_path = fig_dir / sc["fig"]
    fw, fpos, _ = clb.resolve_fig_spec(fig_path, sc.get("fig_w", 5.6), sc.get("fig_pos"), role="weekend")
    if fpos == "below":
        clb.add_para(doc, f"**{sc['title']}**", size=font_sz + 0.3, bold=True, color="164A84", before=12, after=6, line=line_sp, keep_next=True, east_asia="黑体")
        for idx, ln in enumerate(sc["lines"]):
            clb.add_para(doc, ln, size=font_sz, before=0, after=(8 if idx == len(sc["lines"]) - 1 else 18), line=line_sp)
        clb.add_center_pic(doc, fig_path, fw, before=4, after=(8 if is_last else 16))
        return

    wL = int(round((17.0 - fw - 0.35) * 567))
    wR = 9638 - wL
    tbl = doc.add_table(rows=2, cols=2)
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement("w:tblW"); tblW.set(qn("w:w"), "9638"); tblW.set(qn("w:type"), "dxa"); tblPr.append(tblW)
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    cm = OxmlElement("w:tblCellMar")
    for k, v in (("top", "18"), ("bottom", "22"), ("left", "20"), ("right", "20")):
        el = OxmlElement(f"w:{k}"); el.set(qn("w:w"), v); el.set(qn("w:type"), "dxa"); cm.append(el)
    tblPr.append(cm)
    bds = OxmlElement("w:tblBorders")
    for bname in ("top", "left", "right", "insideV", "insideH"):
        b = OxmlElement(f"w:{bname}"); b.set(qn("w:val"), "none"); bds.append(b)
    bb = OxmlElement("w:bottom")
    if not is_last:
        bb.set(qn("w:val"), "single"); bb.set(qn("w:sz"), "4"); bb.set(qn("w:color"), "CBD5E1")
    else:
        bb.set(qn("w:val"), "none")
    bds.append(bb)
    tblPr.append(bds)

    r0 = tbl.rows[0]
    r0._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    c0 = r0.cells[0].merge(r0.cells[1])
    tcPr0 = c0._tc.get_or_add_tcPr()
    for old_w in tcPr0.findall(qn("w:tcW")):
        tcPr0.remove(old_w)
    tcW0 = OxmlElement("w:tcW"); tcW0.set(qn("w:w"), "9638"); tcW0.set(qn("w:type"), "dxa"); tcPr0.append(tcW0)
    c0._tc.remove(c0.paragraphs[0]._p)
    clb.add_para(c0, f"**{sc['title']}**", size=font_sz + 0.3, bold=True, color="164A84", before=0, after=4, line=line_sp, keep_next=True, east_asia="黑体")

    r1 = tbl.rows[1]
    r1._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    cL, cR = r1.cells[0], r1.cells[1]
    for cell, wd in ((cL, wL), (cR, wR)):
        tcPr = cell._tc.get_or_add_tcPr()
        for old_w in tcPr.findall(qn("w:tcW")):
            tcPr.remove(old_w)
        tcW = OxmlElement("w:tcW"); tcW.set(qn("w:w"), str(wd)); tcW.set(qn("w:type"), "dxa"); tcPr.append(tcW)

    cL._tc.remove(cL.paragraphs[0]._p)
    for idx, ln in enumerate(sc["lines"]):
        clb.add_para(cL, ln, size=font_sz, before=0, after=(0 if idx == len(sc["lines"]) - 1 else 22), line=line_sp)

    tcPrR = cR._tc.get_or_add_tcPr()
    va = OxmlElement("w:vAlign"); va.set(qn("w:val"), "center"); tcPrR.append(va)
    pR = cR.paragraphs[0]
    pPrR = pR._p.get_or_add_pPr()
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); pPrR.append(jc)
    spR = OxmlElement("w:spacing"); spR.set(qn("w:before"), "0"); spR.set(qn("w:after"), "0"); spR.set(qn("w:line"), "240"); spR.set(qn("w:lineRule"), "auto"); pPrR.append(spR)
    pR.add_run().add_picture(str(fig_path), width=clb.Cm(fw))
    clb.add_para(doc, "", size=2, before=0, after=8, line=20)


def build_weekend(spec: dict):
    out_dir = Path(spec["out_dir"]).expanduser()
    fig_dir = Path(spec["fig_dir"]).expanduser()
    school_name = spec.get("school_name")
    term = spec.get("term")
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = spec["name_stem"]

    stu_docx = out_dir / f"{stem}·教材全面回归填空（周末作业）.docx"
    stu_pages = 0
    for idx, pr in enumerate(WK_PRESETS):
        doc = clb.init_school_doc(
            spec["unit"],
            spec["lecture_line"],
            spec.get("front_subtitle", "周末教材全面回归与边角扫盲填空（正面：课本细碎概念与易漏规律）"),
            header_kind="周末作业", school_name=school_name, term=term,
        )
        for s_idx, (sec_head, items) in enumerate(spec["front_sections"]):
            clb.add_para(
                doc, f"**{sec_head}**",
                size=pr["f_sz"] + 0.3, bold=True, color="164A84",
                before=(24 if s_idx == 0 else pr["h_before"]), after=20, line=pr["f_line"],
                keep_next=True, east_asia="黑体"
            )
            for ln in items:
                clb.add_para(doc, ln, size=pr["f_sz"], before=0, after=pr["f_after"], line=pr["f_line"])

        doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
        clb.add_para(doc, f"**{spec['back_title']}**", size=13.5, bold=True, align="center", before=0, after=24, line=240, east_asia="黑体")
        clb.add_para(doc, spec.get("back_subtitle", "（反面：看课本原图 → 审方向与适用条件 → 扫清考前概念盲区）"), size=10.5, color="4A5568", align="center", before=0, after=36, line=220)

        for sc_idx, sc in enumerate(spec["back_scenarios"]):
            add_scenario_divider_card(doc, sc, fig_dir, font_sz=pr["b_sz"], line_sp=pr["b_line"], is_last=(sc_idx == len(spec["back_scenarios"]) - 1))

        doc.save(str(stu_docx))
        _, stu_pages = clb.export_pdf_lo(stu_docx, f"wk_{idx}")
        if stu_pages in (0, 2):
            break

    ans_docx = out_dir / f"{stem}·教材全面回归填空（周末作业答案）.docx"
    doc_ans = clb.init_school_doc(
        spec["unit"],
        spec["lecture_line"],
        "周末教材全面回归与边角扫盲填空 · 参考答案与易错点拨",
        header_kind="周末作业答案", school_name=school_name, term=term,
    )
    for ln in spec["answer_lines"]:
        if not ln:
            clb.add_para(doc_ans, "", size=6, before=0, after=16, line=120)
        elif ln.startswith("**一、") or ln.startswith("**二、"):
            clb.add_para(doc_ans, ln, size=11.0, bold=True, color="164A84", before=12, after=22, line=232, east_asia="黑体")
        else:
            clb.add_para(doc_ans, ln, size=10.2, before=0, after=20, line=226)
    doc_ans.save(str(ans_docx))
    _, ans_pages = clb.export_pdf_lo(ans_docx, "wk_ans")

    print(f"Weekend Student: {stu_pages} pages -> {stu_docx}")
    print(f"Weekend Answer : {ans_pages} pages -> {ans_docx}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 build_weekend_fill.py <weekend_spec.py|json>")
        sys.exit(1)
    build_weekend(load_spec(Path(sys.argv[1])))
