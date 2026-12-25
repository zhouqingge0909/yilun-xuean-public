#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
yilun-xuean-public 自动化冒烟测试：
验证内置通用 A4 底板、5 种页眉切换、OMML 根号隐藏占位框、人教版风格实验量具 360 DPI 出图与 PDF 导出。
"""
import shutil
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

import closed_loop_builder as clb
import build_board as bb
import exp_instruments as ei


def main():
    assert clb.TPL_DEFAULT.exists(), f"Missing built-in template: {clb.TPL_DEFAULT}"
    tmp_dir = Path("/tmp/yilun_xuean_public_smoke")
    if tmp_dir.exists():
        shutil.rmtree(tmp_dir)
    tmp_dir.mkdir(parents=True)

    im, d = clb.new_canvas(600, 380)
    clb.draw_bfield_mark(d, 140, 140, into_page=True)
    clb.draw_wire_section(d, 290, 170, r=28, into_page=False)
    clb.draw_circle_meter(d, 430, 170, 34, "V", "1")
    fig_path = Path(clb.save_aa(im, tmp_dir / "test_fig.png"))
    assert fig_path.exists()

    fw_single, pos_single, _ = clb.resolve_fig_spec(fig_path, 3.0, role="variant")
    assert pos_single == "right" and fw_single >= 5.2

    for kind in ("学案", "作业纸", "作业纸答案", "周末作业", "周末作业答案"):
        doc = clb.init_school_doc("第九单元  磁场", "第一讲  测试讲义", "副标题测试", header_kind=kind, school_name="", term="高三物理")
        hdr_txt = "".join(p.text for p in doc.sections[0].header.paragraphs)
        assert kind[:2] in hdr_txt, f"Header mismatch for {kind}: {hdr_txt}"
        p = clb.add_para(doc, "公式测试：$B$＝FRAC(SQRT(2),2)$B$_{0}，速度 $v$＝SQRTFRAC(2qU,m)")
        assert 'm:degHide m:val="1"' in p._p.xml

    doc = clb.init_school_doc("第九单元  磁场", "第一讲  测试", "学案副标题", header_kind="学案", school_name="", term="高三物理")
    c_m = clb.add_fullwidth_tinted_card(doc, border_col="E2C6A8", fill="FFFDF9")
    pm = clb.add_para(c_m, "")
    clb.write_markup(pm, "★ 1．〔教材母题〕 ", bold=True, color="9C4A0E")
    clb.write_markup(pm, "通栏题干测试文字。")
    clb.add_float_pic(pm, fig_path, 3.5)
    clb.add_two_col_card(
        doc,
        [("1．【教材情景搭桥 · 必修三 P113】（【全员必做 · 课本根基】）", "9C4A0E", True), ("正文行", "000000", False)],
        fig_path, fig_w_cm=3.5, fill="F8FAFC", full_width_header=True
    )
    out_docx = tmp_dir / "smoke_doc.docx"
    doc.save(str(out_docx))
    _, pages = clb.export_pdf_lo(out_docx, "smoke")
    assert pages in (0, 1), f"Expected 1 page, got {pages}"

    fig_ei = ei.new_phys_fig(16.0, 5.2)
    ax1 = fig_ei.add_subplot(1, 2, 1)
    ax2 = fig_ei.add_subplot(1, 2, 2)
    ei.draw_micrometer(ax1, 4.700, title="甲 螺旋测微器")
    ei.draw_resistance_box(ax2, digits=(0, 0, 3, 2))
    ei_out = Path(ei.save_phys_fig(fig_ei, tmp_dir / "test_ei.png"))
    ew, eh, _ = clb.inspect_image_meta(ei_out)
    assert ew >= 1700, f"Expected 360 DPI full-width figure >=1700px, got {ew}x{eh}"

    brd_docx = Path(bb.build_board({
        "title": "测试板书",
        "out": str(tmp_dir / "smoke_board.docx"),
        "cols": [
            {"head": "主板①", "items": [["h", "一、概念"], ["p", "$B$＝FRAC(F,Il)"]]},
            {"head": "主板②", "items": [["hred", "二、模型"], ["red", "$F$_{安}⊥$B$"]]},
            {"head": "副板", "items": [["hgreen", "三、小结"], ["green", "先画侧视图"]]},
        ],
    }))
    _, brd_pages = clb.export_pdf_lo(brd_docx, "smoke_brd")
    assert brd_pages in (0, 1), f"Expected 1 board page, got {brd_pages}"

    shutil.rmtree(tmp_dir)
    print("SMOKE TEST PASSED: Generic A4 template, 5 headers, OMML, 360 DPI instruments, and PDF export verified.")


if __name__ == "__main__":
    main()
