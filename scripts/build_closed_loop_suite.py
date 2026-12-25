#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
yilun-xuean-public 通用数据驱动主构建器（平时备课默认模式）
用法：
  python3 scripts/build_closed_loop_suite.py <suite_spec.py 或 suite_spec.json>
"""
import importlib.util
import json
import shutil
import sys
from pathlib import Path
from docx.enum.text import WD_BREAK

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import closed_loop_builder as clb
import build_full_bank as bfb
import build_board as bb

STU_PRESETS = [
    {"sz": 11.4, "line": 244, "after": 28, "dict_after": 24, "blank_trim": 0, "fig_scale": 1.00, "q_before": 32, "vpad": 24},
    {"sz": 11.0, "line": 234, "after": 20, "dict_after": 18, "blank_trim": 0, "fig_scale": 1.00, "q_before": 24, "vpad": 20},
    {"sz": 10.6, "line": 220, "after": 12, "dict_after": 12, "blank_trim": 1, "fig_scale": 1.00, "q_before": 16, "vpad": 14},
    {"sz": 10.2, "line": 208, "after": 8,  "dict_after": 8,  "blank_trim": 2, "fig_scale": 1.00, "q_before": 10, "vpad": 10},
    {"sz": 9.8,  "line": 198, "after": 6,  "dict_after": 6,  "blank_trim": 2, "fig_scale": 1.00, "q_before": 8,  "vpad": 8},
]

HW_PRESETS = [
    {"sz": 11.2, "line": 240, "after": 28, "q1_sz": 10.8, "box_sz": 9.8,  "box_pad": 18, "q4_blanks": 8, "gap_trim": 0, "fig_scale": 1.00},
    {"sz": 11.0, "line": 232, "after": 22, "q1_sz": 10.6, "box_sz": 9.6,  "box_pad": 15, "q4_blanks": 7, "gap_trim": 0, "fig_scale": 1.00},
    {"sz": 10.6, "line": 222, "after": 16, "q1_sz": 10.4, "box_sz": 9.4,  "box_pad": 12, "q4_blanks": 6, "gap_trim": 1, "fig_scale": 1.00},
]

ANS_PRESETS = [
    {"sz": 10.2, "line": 226, "after": 24},
    {"sz": 9.8,  "line": 214, "after": 16},
    {"sz": 9.4,  "line": 204, "after": 12},
    {"sz": 9.0,  "line": 196, "after": 9},
]


def load_spec(spec_path: Path) -> dict:
    if spec_path.suffix == ".json":
        return json.loads(spec_path.read_text(encoding="utf-8"))
    spec = importlib.util.spec_from_file_location("suite_spec_mod", str(spec_path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.SUITE_SPEC


def _write_multiline_stem_with_fig(container, prefix_bold_col, stem_txt, sz, after, line_sp, fig_path=None, fig_w=None, fig_pos='right', voff=0.05):
    parts = [s for s in stem_txt.split("\n") if s.strip()] if ("\n" in stem_txt) else [stem_txt]
    p0 = clb.add_para(
        container, "", size=sz, before=0,
        after=(after if len(parts) == 1 else max(6, after - 8)),
        line=line_sp, keep_next=bool(fig_path and fig_pos == "below")
    )
    if prefix_bold_col:
        pfx_txt, pfx_col = prefix_bold_col
        clb.write_markup(p0, pfx_txt, size=sz, bold=True, color=pfx_col)
    clb.write_markup(p0, parts[0], size=sz, bold=False, color="000000")

    if fig_path and fig_pos == "right":
        clb.add_float_pic(p0, fig_path, fig_w, voff_cm=voff)
    elif fig_path and fig_pos == "below":
        clb.add_center_pic(container, fig_path, fig_w, before=4, after=max(6, after - 6), keep_next=(len(parts) > 1))

    for idx, sub_ln in enumerate(parts[1:]):
        is_last = (idx == len(parts) - 2)
        clb.add_para(container, sub_ln, size=sz, before=0, after=(after if is_last else max(6, after - 8)), line=line_sp)
    return p0


def render_classroom_doc(L: dict, fig_dir: Path, teacher_mode: bool = False, preset_idx: int = 0, school_name=None, term=None):
    pr = STU_PRESETS[preset_idx] if not teacher_mode else {"sz": 11.2, "line": 242, "after": 32, "dict_after": 28, "blank_trim": 0, "fig_scale": 1.0, "q_before": 38, "vpad": 28}
    b_trim = pr.get("blank_trim", 0)
    q_before = pr.get("q_before", 38)
    vpad = pr.get("vpad", 28)
    sub = L["sub_tea"] if teacher_mode else L["sub_stu"]
    doc = clb.init_school_doc(L["unit"], L["lecture_line"], sub, header_kind="学案", school_name=school_name, term=term)

    clb.add_section_banner(
        doc,
        "模块一　课前 5 分钟 · 回归人教版教材默写",
        "（早读翻开课本抄准原话与适用条件；课首 3 分钟核对＋口头排雷）",
        fill="EBF2F8", border_col="1F5FA8", text_col="164A84"
    )
    d_list = L["dictation_tea"] if teacher_mode else L["dictation_stu"]
    for idx, line in enumerate(d_list):
        clb.add_para(doc, line, size=pr["sz"], before=(20 if idx == 0 else 0), after=pr["dict_after"], line=pr["line"])

    if teacher_mode and L.get("oral_traps"):
        clb.add_boxed_block(doc, L["oral_traps"], fill="FFF6F5", border_col="C00000", border_style="dashed", font_sz=10.5, line_sp=230, pad_v=34)

    clb.add_section_banner(
        doc,
        "模块二　课堂 40 分钟 · 1 道教材母题溯源 ＋ 核心真题变式",
        "（前 10 分钟母题立模画过程图；后 30 分钟讲 1 练 1 从容讲透）",
        fill="FDF4EA", border_col="C96A1B", text_col="9C4A0E"
    )

    m = L["muti"]
    m_stars = "★" * m["stars"]
    c_muti = clb.add_fullwidth_tinted_card(doc, border_col="E2C6A8", fill="FFFDF9", vpad=vpad)
    m_fig_path = (fig_dir / m["fig"]) if m.get("fig") else None
    m_fw, m_fpos = (None, "right")
    if m_fig_path:
        m_fw, m_fpos, _ = clb.resolve_fig_spec(m_fig_path, m.get("fig_w"), m.get("fig_pos"), role="muti")
    _write_multiline_stem_with_fig(
        c_muti, (f"{m_stars} 1．{m['tag']} ", "9C4A0E"), m["stem"],
        sz=pr["sz"], after=pr["after"], line_sp=pr["line"],
        fig_path=m_fig_path, fig_w=m_fw, fig_pos=m_fpos, voff=0.05
    )
    if not teacher_mode:
        if m.get("stu_guide"):
            clb.add_para(c_muti, m["stu_guide"], size=pr["sz"] - 1.0, color="1F5FA8", left_dxa=120, before=4, after=pr["after"], line=pr["line"] - 8)
        raw_mb = m.get("blank_lines", 3)
        n_blanks = max(1, raw_mb - b_trim) if raw_mb > 0 else 0
        for idx_b in range(n_blanks):
            clb.add_para(c_muti, "", size=pr["sz"], before=0, after=(0 if idx_b == n_blanks - 1 else pr["after"]), line=pr["line"])
    else:
        if m.get("tea_sol_fig"):
            clb.add_two_col_card(
                doc, m["tea_model"], fig_dir / m["tea_sol_fig"], fig_w_cm=m.get("tea_sol_fig_w", 5.4),
                border_col="B8CEE2", fill="F6FAFD", font_sz=10.2, line_sp=230, vpad=28
            )
        elif m.get("tea_model"):
            clb.add_boxed_block(doc, m["tea_model"], fill="F6FAFD", border_col="1F5FA8", border_style="dashed", font_sz=10.2, line_sp=230, pad_v=32)

    for q in L["variants"]:
        star_str = "★" * q["stars"]
        q_fig_path = (fig_dir / q["fig"]) if q.get("fig") else None
        q_fw, q_fpos = (None, "right")
        if q_fig_path:
            q_fw, q_fpos, _ = clb.resolve_fig_spec(q_fig_path, q.get("fig_w"), q.get("fig_pos"), role="variant")

        if q.get("is_calc"):
            parts = [s for s in q["stem"].split("\n") if s.strip()] if ("\n" in q["stem"]) else [q["stem"]]
            head_0 = f"**{star_str} {q['num']}．{q['tag']}** {parts[0]}"
            p_stem = clb.add_para(
                doc, head_0, size=pr["sz"], before=q_before,
                after=(pr["after"] if len(parts) == 1 else max(6, pr["after"] - 8)),
                line=pr["line"], keep_next=bool(q_fig_path and q_fpos == "below")
            )
            if q_fig_path and q_fpos == "right":
                clb.add_float_pic(p_stem, q_fig_path, q_fw, voff_cm=q.get("voff", 0.05))
            elif q_fig_path and q_fpos == "below":
                clb.add_center_pic(doc, q_fig_path, q_fw, before=4, after=max(6, pr["after"] - 6), keep_next=(len(parts) > 1))
            for idx_s, sub_ln in enumerate(parts[1:]):
                is_ls = (idx_s == len(parts) - 2)
                clb.add_para(doc, sub_ln, size=pr["sz"], before=0, after=(pr["after"] if is_ls else max(6, pr["after"] - 8)), line=pr["line"])
            if not teacher_mode:
                raw_qb = q.get("blank_lines", 3)
                nb_q = max(1, raw_qb - b_trim) if raw_qb > 0 else 0
                for _ in range(nb_q):
                    clb.add_para(doc, "", size=pr["sz"], before=0, after=pr["after"], line=pr["line"])
        else:
            head_txt = f"**{star_str} {q['num']}．{q['tag']}** {q['stem']}"
            p_stem = clb.add_para(doc, head_txt, size=pr["sz"], before=q_before, after=pr["after"], line=pr["line"], keep_next=bool(q_fig_path and q_fpos == "below"))
            if q_fig_path and q_fpos == "below":
                clb.add_center_pic(doc, q_fig_path, q_fw, before=4, after=max(6, pr["after"] - 6), keep_next=True)
            first_opt_p = None
            for i, opt in enumerate(q["opts"]):
                if q.get("opt_raw"):
                    txt_o = ("A. " if i == 0 else "C. ") + opt
                elif q.get("special_ab"):
                    txt_o = ("A. ", "C. ", "D. ")[i] + opt
                else:
                    txt_o = f"{'ABCD'[i]}. {opt}"
                po = clb.add_para(doc, txt_o, size=pr["sz"], left_dxa=300, before=0, after=max(6, pr["after"] - 4), line=pr["line"] - 4)
                first_opt_p = first_opt_p or po
            if q_fig_path and q_fpos == "right":
                use_stem = q.get("anchor_stem", True)
                target_p = p_stem if use_stem else (first_opt_p or p_stem)
                clb.add_float_pic(target_p, q_fig_path, q_fw, voff_cm=q.get("voff", (0.04 if use_stem else -0.15)))
            if not teacher_mode:
                raw_ba = q.get("blank_after", 0)
                nb_a = max(0, raw_ba - b_trim)
                for _ in range(nb_a):
                    clb.add_para(doc, "", size=pr["sz"], before=0, after=pr["after"], line=pr["line"])

        if teacher_mode:
            clb.add_para(doc, q["tea_diff"], size=10.2, bold=True, color="1F5FA8", before=10, after=18, line=230)
            clb.add_para(doc, q["tea_ans"], size=10.2, color="C00000", before=0, after=32, line=232)
        elif q.get("page_break_after"):
            p_brk = clb.add_para(doc, "", size=6, before=0, after=0, line=120)
            p_brk.add_run().add_break(WD_BREAK.PAGE)

    sf = L["self_study"]
    sf_stars = "★" * sf["stars"]
    c_sf = clb.add_fullwidth_tinted_card(doc, border_col="81C784", fill="F4FBF4", vpad=vpad)
    sf_fig_path = (fig_dir / sf["fig"]) if sf.get("fig") else None
    sf_fw, sf_fpos = (None, "right")
    if sf_fig_path:
        sf_fw, sf_fpos, _ = clb.resolve_fig_spec(sf_fig_path, sf.get("fig_w"), sf.get("fig_pos"), role="self_study")
    _write_multiline_stem_with_fig(
        c_sf, (f"{sf_stars} {sf['num']}．{sf['tag']} ", "2E7D32"), sf["stem"],
        sz=pr["sz"], after=pr["after"], line_sp=pr["line"],
        fig_path=sf_fig_path, fig_w=sf_fw, fig_pos=sf_fpos, voff=0.06
    )
    for idx_o, o_ln in enumerate(sf.get("opts_2col", [])):
        is_last_o = (idx_o == len(sf["opts_2col"]) - 1) and (not teacher_mode) and (sf.get("blank_lines", 2) == 0)
        clb.add_para(c_sf, o_ln, size=pr["sz"], left_dxa=300, before=0, after=(0 if is_last_o else max(8, pr["after"] - 4)), line=pr["line"] - 4)
    if teacher_mode:
        clb.add_para(c_sf, sf["solution"], size=10.2, color="1E4620", before=10, after=0, line=230)
    else:
        raw_sb = sf.get("blank_lines", 2)
        nb_sf = max(1, raw_sb - b_trim) if raw_sb > 0 else 0
        for idx_sb in range(nb_sf):
            clb.add_para(c_sf, "", size=pr["sz"], before=0, after=(0 if idx_sb == nb_sf - 1 else pr["after"]), line=pr["line"])
    return doc


def render_hw_student(L: dict, fig_dir: Path, preset_idx: int = 0, school_name=None, term=None):
    pr = HW_PRESETS[preset_idx]
    g_trim = pr.get("gap_trim", 0)
    hw = L["hw"]
    doc = clb.init_school_doc(
        L["unit"], L["lecture_line"],
        "课后 30 分钟分层作业纸（全员必做 1·2·3·4(1)(2)·5；★A组必冲 4(3)；无过程图退回！）",
        header_kind="作业纸", school_name=school_name, term=term,
    )

    q1 = hw["q1_bridge"]
    q1_lines = [(q1["title"], "9C4A0E", True)] + [(ln, "000000", False) for ln in q1["lines"]]
    clb.add_two_col_card(
        doc, q1_lines, fig_dir / q1["fig"], fig_w_cm=q1.get("fig_w", 5.6),
        border_col="CBD5E1", fill="F8FAFC", font_sz=pr["q1_sz"], line_sp=pr["line"] - 8, vpad=26,
        full_width_header=True, fig_pos=q1.get("fig_pos", "auto"),
    )

    for q in hw["mc_questions"]:
        stars = "★" * q["stars"]
        p_mc = clb.add_para(doc, f"**{stars}** {q['stem']}", size=pr["sz"], before=42, after=max(10, pr["after"] - 6), line=pr["line"])
        mc_fig = (fig_dir / q["fig"]) if q.get("fig") else None
        mc_fw, mc_fpos = (None, "right")
        if mc_fig:
            mc_fw, mc_fpos, _ = clb.resolve_fig_spec(mc_fig, q.get("fig_w"), q.get("fig_pos"), role="hw_mc")
        if mc_fig and mc_fpos == "below":
            clb.add_center_pic(doc, mc_fig, mc_fw, before=6, after=max(10, pr["after"] - 8))
        first_p = None
        for i, o in enumerate(q["opts"]):
            txt = (("A. " if i == 0 else "C. ") + o) if q.get("opt_raw") else f"{'ABCD'[i]}. {o}"
            po = clb.add_para(doc, txt, size=pr["sz"] - 0.2, left_dxa=300, before=0, after=max(8, pr["after"] - 8), line=pr["line"] - 6)
            first_p = first_p or po
        if mc_fig and mc_fpos == "right":
            use_stem = q.get("anchor_stem", True)
            clb.add_float_pic(p_mc if use_stem else (first_p or p_mc), mc_fig, mc_fw, voff_cm=(0.04 if use_stem else -0.15))
        clb.add_para(doc, q["trace_hint"], size=pr["sz"] - 1.2, color="5A6577", left_dxa=180, before=8, after=pr["after"], line=pr["line"] - 10)
        n_gap = max(0, q.get("gap", 1) - g_trim)
        for _ in range(n_gap):
            clb.add_para(doc, "", size=pr["sz"], before=0, after=pr["after"], line=pr["line"])
        if q.get("page_break_after"):
            doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)

    q4 = hw["calc_q4"]
    stars4 = "★" * q4["stars"]
    p4_0 = clb.add_para(doc, f"**{stars4}** {q4['lines'][0]}", size=pr["sz"], before=10, after=max(10, pr["after"] - 8), line=pr["line"])
    q4_fig = (fig_dir / q4["fig"]) if q4.get("fig") else None
    if q4_fig:
        q4_fw, q4_fpos, _ = clb.resolve_fig_spec(q4_fig, q4.get("fig_w"), q4.get("fig_pos"), role="hw_calc")
        if q4_fpos == "below":
            clb.add_center_pic(doc, q4_fig, q4_fw, before=6, after=max(10, pr["after"] - 8))
        else:
            clb.add_float_pic(p4_0, q4_fig, q4_fw, voff_cm=0.04)
    for ln in q4["lines"][1:]:
        clb.add_para(doc, ln, size=pr["sz"] - 0.2, left_dxa=220, before=0, after=max(10, pr["after"] - 8), line=pr["line"] - 4)
    clb.add_boxed_block(
        doc, q4["box_lines"], fill="F8FAFC", border_col="94A3B8", border_style="dashed",
        sz_border="6", font_sz=pr["box_sz"], line_sp=208, pad_v=pr["box_pad"]
    )
    for _ in range(pr["q4_blanks"]):
        clb.add_para(doc, "", size=pr["sz"], before=0, after=pr["after"], line=pr["line"])

    q5 = hw["cuoti_q5"]
    stars5 = "★" * q5["stars"]
    p5_0 = clb.add_para(doc, f"**{stars5}** {q5['stem']}", size=pr["sz"], before=42, after=max(10, pr["after"] - 8), line=pr["line"])
    q5_fig = (fig_dir / q5["fig"]) if q5.get("fig") else None
    q5_fw, q5_fpos = (None, "right")
    if q5_fig:
        q5_fw, q5_fpos, _ = clb.resolve_fig_spec(q5_fig, q5.get("fig_w"), q5.get("fig_pos"), role="hw_cuoti")
    if q5_fig and q5_fpos == "below":
        clb.add_center_pic(doc, q5_fig, q5_fw, before=6, after=max(10, pr["after"] - 8))
    first_5 = None
    for o_ln in q5["opts_2col"]:
        p5 = clb.add_para(doc, o_ln, size=pr["sz"] - 0.2, left_dxa=300, before=0, after=max(8, pr["after"] - 8), line=pr["line"] - 6)
        first_5 = first_5 or p5
    if q5_fig and q5_fpos == "right":
        use_stem5 = q5.get("anchor_stem", True)
        clb.add_float_pic(p5_0 if use_stem5 else (first_5 or p5_0), q5_fig, q5_fw, voff_cm=(0.04 if use_stem5 else -0.15))
    clb.add_para(doc, q5["trace_hint"], size=pr["sz"] - 1.2, color="5A6577", left_dxa=180, before=6, after=0, line=pr["line"] - 10)
    return doc


def render_hw_answer(L: dict, preset_idx: int = 0, school_name=None, term=None):
    pr = ANS_PRESETS[preset_idx]
    hw = L["hw"]
    doc = clb.init_school_doc(L["unit"], L["lecture_line"], "分层作业纸 · 参考答案与高考四步采分标准", header_kind="作业纸答案", school_name=school_name, term=term)
    for a_ln in hw["answers"]:
        clb.add_para(doc, a_ln, size=pr["sz"], before=0, after=pr["after"], line=pr["line"])
    clb.add_para(
        doc,
        f"**【附：本课时学案 ★A组自研题详解】** {L['self_study']['solution']}",
        size=pr["sz"] - 0.3, color="1E4620", before=16, after=0, line=pr["line"] - 6
    )
    return doc


def build_suite(spec: dict):
    root_out = Path(spec["root_out"]).expanduser()
    fig_dir = Path(spec["fig_dir"]).expanduser()
    school_name = spec.get("school_name")
    term = spec.get("term")
    root_out.mkdir(parents=True, exist_ok=True)

    if spec.get("teacher_src") and spec.get("bank_spec"):
        bank_name = spec.get("bank_filename", "1-例题习题全库整合（分类+定级+删留台账）.docx")
        bank_master = root_out / bank_name
        bfb.build_bank(Path(spec["teacher_src"]).expanduser(), bank_master, spec["bank_spec"], spec.get("bank_title"))
        for L in spec["lessons"]:
            les_dir = root_out / L["folder_name"]
            les_dir.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(bank_master, les_dir / bank_name)

    blind_lines = [f"# {spec.get('lecture_title', '闭环备课')} · 独立专家盲审题本（不含参考答案）\n"]

    for L in spec["lessons"]:
        cnum = L["code_num"]
        short = L["short"]
        out_dir = root_out / L["folder_name"]
        out_dir.mkdir(parents=True, exist_ok=True)

        tea_docx = out_dir / f"2-{short}·课堂闭环学案（教师版）.docx"
        render_classroom_doc(L, fig_dir, teacher_mode=True, school_name=school_name, term=term).save(str(tea_docx))
        _, tea_pages = clb.export_pdf_lo(tea_docx, f"L{cnum}_tea")

        stu_docx = out_dir / f"3-{short}·课堂闭环学案（学生版）.docx"
        stu_pages = 0
        for p_idx in range(len(STU_PRESETS)):
            render_classroom_doc(L, fig_dir, teacher_mode=False, preset_idx=p_idx, school_name=school_name, term=term).save(str(stu_docx))
            _, stu_pages = clb.export_pdf_lo(stu_docx, f"L{cnum}_stu_{p_idx}")
            if stu_pages in (0, 2):
                break
        if stu_pages > 2:
            render_classroom_doc(L, fig_dir, teacher_mode=False, preset_idx=2, school_name=school_name, term=term).save(str(stu_docx))
            _, stu_pages = clb.export_pdf_lo(stu_docx, f"L{cnum}_stu_hd")

        board_cfg = dict(L["board"])
        board_cfg["out"] = str(out_dir / f"4-{short}·板书设计.docx")
        board_docx = Path(bb.build_board(board_cfg))
        _, board_pages = clb.export_pdf_lo(board_docx, f"L{cnum}_board")

        hw_docx = out_dir / f"{L['hw']['name_stem']}分层作业纸.docx"
        hw_pages = 0
        for p_idx in range(len(HW_PRESETS)):
            render_hw_student(L, fig_dir, preset_idx=p_idx, school_name=school_name, term=term).save(str(hw_docx))
            _, hw_pages = clb.export_pdf_lo(hw_docx, f"L{cnum}_hw_{p_idx}")
            if hw_pages in (0, 2):
                break
        if hw_pages > 2:
            render_hw_student(L, fig_dir, preset_idx=1, school_name=school_name, term=term).save(str(hw_docx))
            _, hw_pages = clb.export_pdf_lo(hw_docx, f"L{cnum}_hw_hd")

        ans_docx = out_dir / f"{L['hw']['name_stem']}分层作业纸答案.docx"
        ans_pages = 0
        for p_idx in range(len(ANS_PRESETS)):
            render_hw_answer(L, preset_idx=p_idx, school_name=school_name, term=term).save(str(ans_docx))
            _, ans_pages = clb.export_pdf_lo(ans_docx, f"L{cnum}_ans_{p_idx}")
            if ans_pages in (0, 1):
                break

        print(f"=== Lesson {cnum} ({short}) ===")
        print(f"  Teacher Handout: {tea_pages} pages")
        print(f"  Student Handout: {stu_pages} pages")
        print(f"  Board Design   : {board_pages} pages")
        print(f"  Homework Sheet : {hw_pages} pages")
        print(f"  Homework Answer: {ans_pages} pages")

        blind_lines.append(f"\n## 第{cnum}课时：{L['lecture_line']}（{short}）\n")
        blind_lines.append("### A. 课前5分钟教材默写")
        blind_lines.extend(L["dictation_stu"])
        blind_lines.append("\n### B. 课堂第1题【教材母题溯源】")
        blind_lines.append(L["muti"]["tag"])
        blind_lines.append(L["muti"]["stem"])
        if L["muti"].get("fig"):
            blind_lines.append(f"配图路径：{fig_dir / L['muti']['fig']}")
        blind_lines.append("\n### C. 课后30分钟【5题分层作业纸】")
        q1 = L["hw"]["q1_bridge"]
        blind_lines.append(q1["title"])
        blind_lines.extend(q1["lines"])
        blind_lines.append(f"配图路径：{fig_dir / q1['fig']}")
        for q in L["hw"]["mc_questions"]:
            blind_lines.append("\n" + q["stem"])
            for i, o in enumerate(q["opts"]):
                blind_lines.append((("A. " if i == 0 else "C. ") + o) if q.get("opt_raw") else f"{'ABCD'[i]}. {o}")
            blind_lines.append(f"配图路径：{fig_dir / q['fig']}")
        q4 = L["hw"]["calc_q4"]
        blind_lines.append("\n" + "\n".join(q4["lines"]))
        blind_lines.append(f"配图路径：{fig_dir / q4['fig']}")
        q5 = L["hw"]["cuoti_q5"]
        blind_lines.append("\n" + q5["stem"])
        blind_lines.extend(q5["opts_2col"])
        blind_lines.append(f"配图路径：{fig_dir / q5['fig']}")

    blind_out = Path(spec.get("blind_out", fig_dir.parent / "blind_review.txt")).expanduser()
    blind_out.parent.mkdir(parents=True, exist_ok=True)
    blind_out.write_text("\n".join(blind_lines), encoding="utf-8")
    print("Wrote blind review file:", blind_out)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 build_closed_loop_suite.py <suite_spec.py|json>")
        sys.exit(1)
    build_suite(load_spec(Path(sys.argv[1])))
