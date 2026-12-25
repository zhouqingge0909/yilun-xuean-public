# -*- coding: utf-8 -*-
"""
yilun-xuean-public 高中物理实验精密量具与表盘「人教版教科书纤细精密风 · 大图大字版」矢量绘图库 (360 DPI)

源自 2019 人教版高中物理全套六册教材插图美学校准规范：
1. 【大图大字】：按 Word 最终真实物理厘米数 (15.2~16.2 cm 满版芯宽) 1:1 创建画布，图内数字/符号 11.5~13.5 pt。
2. 【纤细精密线宽】：主轴/基准线 1.0~1.1 pt，元件轮廓/导线/主刻线 0.80~0.90 pt，次刻线 0.55~0.65 pt。
3. 【教科书字体】：中文用正统宋体常规字重，数字与单位用 STIX/Times 衬线正体，物理量用斜体。
4. 【低饱和色板】：指针与图线用人教灰玫红/品红 (#C34A63)，填充用淡橙 (#FCE3C8)、淡黄 (#FDF3D9)、浅冰蓝 (#EEF6FA)。
"""
from pathlib import Path
import math
import os

os.environ.setdefault("MPLCONFIGDIR", "/tmp/mpl_yilun_public")

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, Circle, Polygon, Arc

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = [
    "SimSong", "SimSun", "STSong", "Songti SC", "Noto Serif CJK SC",
    "PingFang SC", "Microsoft YaHei", "Arial Unicode MS", "DejaVu Sans"
]
plt.rcParams["mathtext.fontset"] = "stix"
plt.rcParams["axes.unicode_minus"] = False

C_INK = "#161A20"
C_METAL = "#F0F7FA"
C_BRASS = "#FCE3C8"       # 人教淡橙
C_BRASS_DEEP = "#F7D6B0"
C_YELLOW = "#FDF3D9"      # 人教淡黄
C_ROSE = "#C34A63"        # 人教品红/暗玫
C_BLUE = "#2B6CB0"
C_TEAL = "#2B8A9D"
C_GRID_MAJ = "#4A9CB0"    # 人教粗网格深青
C_GRID_MIN = "#A8D8DC"    # 人教细网格浅青
C_PANEL = "#F6FAFC"
C_ZOOM_BG = "#FFFDF7"

TB_ARROW = "-|>,head_length=0.72,head_width=0.20"


def _rm(val) -> str:
    return rf"$\mathrm{{{val}}}$"


def new_phys_fig(width_cm: float, height_cm: float, dpi: int = 360):
    return plt.figure(figsize=(width_cm / 2.54, height_cm / 2.54), dpi=dpi, facecolor="white")


def save_phys_fig(fig, out_path, dpi: int = 360, pad_inches: float = 0.06):
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out_path), dpi=dpi, bbox_inches="tight", pad_inches=pad_inches, facecolor="white")
    plt.close(fig)
    return str(out_path)


def draw_vernier_caliper(ax, reading_mm: float, divisions: int = 10, title: str = ""):
    ax.set_axis_off()
    prec = 1.0 / divisions
    main_int = int(math.floor(reading_mm + 1e-9))
    k_align = int(round((reading_mm - main_int) / prec))
    if k_align >= divisions:
        main_int += 1
        k_align = 0
    zero_pos = main_int + k_align * prec
    step_v = (divisions - 1.0) / divisions

    if divisions == 10:
        x_min = max(0, main_int - 2.8)
        x_max = zero_pos + 10 * step_v + 2.6
        n_draw = 10
    elif divisions == 20:
        x_min = max(0, main_int - 3.2)
        x_max = zero_pos + 20 * step_v + 2.2
        n_draw = 20
    else:
        max_k_vis = min(50, max(21, k_align + 6))
        x_min = max(0, main_int - 2.4)
        x_max = zero_pos + max_k_vis * step_v + 2.2
        n_draw = max_k_vis

    span = x_max - x_min
    ax.set_xlim(x_min - 1.5, x_max + 1.0)
    ax.set_ylim(-2.08, 1.78)

    ax.add_patch(patches.Rectangle((x_min, 0.0), span, 1.38, facecolor=C_METAL, edgecolor=C_INK, lw=0.88))

    m_start = int(math.ceil(x_min))
    m_end = int(math.floor(x_max))
    for mm in range(m_start, m_end + 1):
        if mm % 10 == 0:
            tk_h, lw = 0.60, 0.95
            cm_val = mm // 10
            lbl = rf"$\mathrm{{{cm_val}\ cm}}$" if (mm + 10 > m_end) else _rm(cm_val)
            ax.text(mm, 0.68, lbl, ha="center", va="bottom", fontsize=12.5, color=C_INK)
        elif mm % 5 == 0:
            tk_h, lw = 0.44, 0.78
        else:
            tk_h, lw = 0.29, 0.62
        ax.plot([mm, mm], [0.0, tk_h], color=C_INK, lw=lw, solid_capstyle="butt")

    v_left = zero_pos - 1.0
    v_right = min(x_max - 0.2, zero_pos + n_draw * step_v + 1.05)
    ax.add_patch(patches.Rectangle((v_left, -1.36), v_right - v_left, 1.36, facecolor=C_BRASS, edgecolor=C_INK, lw=0.88))

    for k in range(0, n_draw + 1):
        xv = zero_pos + k * step_v
        if xv > v_right - 0.12:
            break
        is_major = (k % 5 == 0)
        is_num = (
            (divisions == 10 and k in (0, 5, 10))
            or (divisions == 20 and k % 5 == 0)
            or (divisions == 50 and k % 10 == 0)
        )
        tk_h = 0.48 if is_num else (0.36 if is_major else 0.25)
        lw = 0.90 if is_num else (0.72 if is_major else 0.58)
        ax.plot([xv, xv], [0.0, -tk_h], color=C_INK, lw=lw, solid_capstyle="butt")
        if is_num:
            num_txt = _rm(k // 5 if divisions == 50 else k)
            ax.text(xv, -0.56, num_txt, ha="center", va="top", fontsize=12.0, color=C_INK)

    if divisions == 50 and n_draw < 50:
        ax.text((v_left + v_right) * 0.5, -1.50, "（50分度·局部放大）", ha="center", va="top", fontsize=12.0, color=C_INK)
    if title:
        ax.text(x_min - 0.38, 0.0, title, ha="right", va="center", fontsize=12.8, color=C_INK)


def draw_micrometer(ax, reading_mm: float, title: str = ""):
    ax.set_axis_off()
    half_steps = int(math.floor(reading_mm / 0.5 + 1e-9))
    base_mm = half_steps * 0.5
    thimble_val = (reading_mm - base_mm) / 0.01

    max_sleeve_x = base_mm + 0.26
    x_zero = 0.58
    edge_x = x_zero + max_sleeve_x

    ax.set_xlim(-0.25, edge_x + 3.55)
    ax.set_ylim(-6.8, 7.8)

    ax.add_patch(patches.Rectangle((-0.05, -4.9), edge_x + 0.05, 9.8, facecolor=C_METAL, edgecolor=C_INK, lw=0.90))
    ax.plot([0.18, edge_x], [0.0, 0.0], color=C_INK, lw=1.05)

    for h_i in range(0, half_steps + 1):
        xm = x_zero + h_i * 0.5
        if h_i % 2 == 0:
            mm_int = h_i // 2
            tk_len = 2.15 if mm_int % 5 == 0 else 1.55
            ax.plot([xm, xm], [0.0, -tk_len], color=C_INK, lw=0.82)
            if mm_int % 5 == 0:
                ax.text(xm, -tk_len - 0.35, _rm(mm_int), ha="center", va="top", fontsize=12.5, color=C_INK)
        else:
            ax.plot([xm, xm], [0.0, 1.75], color=C_INK, lw=0.82)

    cone_w, body_w = 2.50, 0.68
    cone = Polygon(
        [(edge_x, -4.9), (edge_x + cone_w, -6.1), (edge_x + cone_w, 6.1), (edge_x, 4.9)],
        closed=True, facecolor=C_BRASS, edgecolor=C_INK, lw=0.90
    )
    ax.add_patch(cone)
    ax.add_patch(patches.Rectangle((edge_x + cone_w, -6.1), body_w, 12.2, facecolor=C_BRASS_DEEP, edgecolor=C_INK, lw=0.90))

    center_k = thimble_val
    k_low = int(math.floor(center_k)) - 6
    k_high = int(math.ceil(center_k)) + 6
    dy_per_div = 0.76
    for k_raw in range(k_low, k_high + 1):
        dy = (k_raw - center_k) * dy_per_div
        if abs(dy) > 4.75:
            continue
        k_mod = k_raw % 50
        is_five = (k_mod % 5 == 0)
        tk_w = 0.80 if is_five else 0.48
        lw = 0.90 if is_five else 0.62
        ax.plot([edge_x, edge_x + tk_w], [dy, dy], color=C_INK, lw=lw)
        if is_five:
            ax.text(edge_x + tk_w + 0.16, dy, _rm(k_mod), ha="left", va="center", fontsize=12.5, color=C_INK)

    if title:
        ax.text((edge_x + 1.35) * 0.5, 6.45, title, ha="center", va="bottom", fontsize=12.5, color=C_INK)


def draw_resistance_box(ax, digits=(0, 0, 3, 2), mults=(r"$\times 100$", r"$\times 10$", r"$\times 1$", r"$\times 0.1$"), title="乙　电阻箱面板"):
    ax.set_axis_off()
    ax.set_xlim(0, 10.4)
    ax.set_ylim(-1.48, 11.2)

    box = FancyBboxPatch((0.25, -0.15), 9.9, 11.05, boxstyle="round,pad=0.10,rounding_size=0.38",
                         facecolor=C_PANEL, edgecolor=C_INK, lw=0.95)
    ax.add_patch(box)

    centers = [(2.75, 8.45), (7.65, 8.45), (2.75, 3.15), (7.65, 3.15)]
    R_outer, R_num, R_knob = 1.84, 1.34, 0.46

    for (cx, cy), dig, m_txt in zip(centers, digits, mults):
        ax.add_patch(Circle((cx, cy), R_outer, facecolor="white", edgecolor=C_INK, lw=0.88))
        ax.add_patch(Circle((cx, cy), R_knob, facecolor=C_BRASS, edgecolor=C_INK, lw=0.75))
        for n in range(10):
            ang_deg = -90.0 - (n - dig) * 36.0
            rad = math.radians(ang_deg)
            nx = cx + R_num * math.cos(rad)
            ny = cy + R_num * math.sin(rad)
            is_sel = (n == dig)
            lbl = rf"$\mathbf{{{n}}}$" if is_sel else _rm(n)
            ax.text(nx, ny, lbl, ha="center", va="center",
                    fontsize=(13.5 if is_sel else 11.2), color=(C_ROSE if is_sel else C_INK))
        tri_y = cy - R_outer - 0.10
        tri = Polygon([(cx, tri_y), (cx - 0.20, tri_y - 0.32), (cx + 0.20, tri_y - 0.32)],
                      closed=True, facecolor=C_ROSE, edgecolor=C_ROSE, lw=0.5)
        ax.add_patch(tri)
        m_disp = m_txt if "$" in m_txt else m_txt.replace("×", r"$\times$")
        ax.text(cx, tri_y - 0.40, m_disp, ha="center", va="top", fontsize=12.0, color=C_INK)

    for tx in (4.15, 6.25):
        ax.add_patch(Circle((tx, 0.42), 0.16, facecolor=C_BRASS_DEEP, edgecolor=C_INK, lw=0.80))
    ax.text(5.2, 0.42, r"$\mathrm{\Omega}$", ha="center", va="center", fontsize=13.5, color=C_INK)
    if title:
        ax.text(5.2, -0.52, title, ha="center", va="top", fontsize=12.5, color=C_INK)


def draw_analog_meter(ax, max_val: float = 3.0, reading: float = 1.20, unit: str = "V",
                      major_vals=(0, 1, 2, 3), n_sub_total: int = 30, title: str = ""):
    ax.set_axis_off()
    ax.set_xlim(-3.25, 3.25)
    ax.set_ylim(-0.70, 3.45)

    panel = FancyBboxPatch((-3.05, -0.05), 6.1, 3.30, boxstyle="round,pad=0.06,rounding_size=0.20",
                           facecolor=C_PANEL, edgecolor=C_INK, lw=0.90)
    ax.add_patch(panel)

    cy, R_arc = -0.42, 2.34
    ang_left, ang_right = 136.0, 44.0
    ax.add_patch(Arc((0, cy), 2 * R_arc, 2 * R_arc, angle=0, theta1=ang_right, theta2=ang_left, color=C_INK, lw=0.90))

    n_maj_intervals = len(major_vals) - 1
    sub_per_maj = n_sub_total // n_maj_intervals
    for i in range(n_sub_total + 1):
        frac = i / n_sub_total
        ang = ang_left - frac * (ang_left - ang_right)
        rad = math.radians(ang)
        is_maj = (i % sub_per_maj == 0)
        is_mid = (i % (sub_per_maj // 2) == 0) and not is_maj
        t_len = 0.30 if is_maj else (0.21 if is_mid else 0.13)
        lw = 0.90 if is_maj else (0.70 if is_mid else 0.52)
        x0, y0 = R_arc * math.cos(rad), cy + R_arc * math.sin(rad)
        x1, y1 = (R_arc + t_len) * math.cos(rad), cy + (R_arc + t_len) * math.sin(rad)
        ax.plot([x0, x1], [y0, y1], color=C_INK, lw=lw)
        if is_maj:
            v_lbl = major_vals[i // sub_per_maj]
            xl, yl = (R_arc + t_len + 0.28) * math.cos(rad), cy + (R_arc + t_len + 0.28) * math.sin(rad)
            ax.text(xl, yl, _rm(v_lbl), ha="center", va="center", fontsize=12.2, color=C_INK)

    ax.text(-2.60, 2.72, _rm(unit), ha="left", va="center", fontsize=13.5, color=C_INK)
    p_frac = max(0.0, min(1.0, reading / max_val))
    p_ang = math.radians(ang_left - p_frac * (ang_left - ang_right))
    px, py = (R_arc + 0.24) * math.cos(p_ang), cy + (R_arc + 0.24) * math.sin(p_ang)
    pivot_y = 0.12
    t_start = (pivot_y - cy) / max(0.01, (py - cy))
    sx = px * t_start
    ax.annotate("", xy=(px, py), xytext=(sx, pivot_y),
                arrowprops=dict(arrowstyle=TB_ARROW, color=C_ROSE, lw=1.15, mutation_scale=13))
    ax.add_patch(Circle((sx, pivot_y), 0.08, facecolor=C_INK, edgecolor=C_INK, zorder=5))
    if title:
        ax.text(0.0, -0.24, title, ha="center", va="top", fontsize=11.0, color=C_INK)


def draw_multimeter_with_zoom(ax_main, ax_zoom=None, ptr_ohm: float = 13.0, R_mid: float = 15.0, ptr_label: str = ""):
    def _ohm_frac(r_val):
        if math.isinf(r_val):
            return 0.0
        return R_mid / (R_mid + r_val)

    ax_main.set_axis_off()
    ax_main.set_xlim(-4.6, 4.6)
    ax_main.set_ylim(-0.2, 4.45)
    ax_main.add_patch(FancyBboxPatch((-4.4, 0.05), 8.8, 4.20, boxstyle="round,pad=0.06,rounding_size=0.22",
                                     facecolor=C_PANEL, edgecolor=C_INK, lw=0.90))

    cy, R_ohm, R_dc = -1.15, 4.35, 3.42
    ang_L, ang_R = 132.0, 48.0
    for R_a in (R_ohm, R_dc):
        ax_main.add_patch(Arc((0, cy), 2 * R_a, 2 * R_a, angle=0, theta1=ang_R, theta2=ang_L, color=C_INK, lw=0.85))

    ohm_labels = [0, 5, 10, 15, 20, 30, 50, 100]
    ohm_ticks = (
        [i * 0.5 for i in range(0, 10)]
        + [float(x) for x in range(5, 10)]
        + [float(x) for x in range(10, 20, 2)]
        + [20.0, 25.0, 30.0, 35.0, 40.0, 45.0, 50.0, 60.0, 70.0, 80.0, 90.0, 100.0, 150.0, 200.0, 300.0, 500.0]
    )
    for rv in sorted(set(ohm_ticks)):
        fr = _ohm_frac(rv)
        ang = math.radians(ang_L - fr * (ang_L - ang_R))
        is_lbl = any(abs(rv - lv) < 1e-6 for lv in ohm_labels)
        tl = 0.28 if is_lbl else 0.15
        lw = 0.85 if is_lbl else 0.55
        ax_main.plot([R_ohm * math.cos(ang), (R_ohm + tl) * math.cos(ang)],
                     [cy + R_ohm * math.sin(ang), cy + (R_ohm + tl) * math.sin(ang)], color=C_INK, lw=lw)
        if is_lbl:
            ax_main.text((R_ohm + tl + 0.26) * math.cos(ang), cy + (R_ohm + tl + 0.26) * math.sin(ang),
                         _rm(int(rv)), ha="center", va="center", fontsize=11.0, color=C_INK)
    ang_inf = math.radians(ang_L)
    ax_main.plot([R_ohm * math.cos(ang_inf), (R_ohm + 0.28) * math.cos(ang_inf)],
                 [cy + R_ohm * math.sin(ang_inf), cy + (R_ohm + 0.28) * math.sin(ang_inf)], color=C_INK, lw=0.85)
    ax_main.text((R_ohm + 0.54) * math.cos(ang_inf), cy + (R_ohm + 0.54) * math.sin(ang_inf), r"$\infty$",
                 ha="center", va="center", fontsize=12.5, color=C_INK)
    ax_main.text(3.75, 2.35, r"$\mathrm{\Omega}$", fontsize=12.5, color=C_INK)

    for i in range(51):
        fr = i / 50.0
        ang = math.radians(ang_L - fr * (ang_L - ang_R))
        is_m = (i % 10 == 0)
        is_h = (i % 5 == 0) and not is_m
        tl = 0.24 if is_m else (0.17 if is_h else 0.10)
        ax_main.plot([R_dc * math.cos(ang), (R_dc - tl) * math.cos(ang)],
                     [cy + R_dc * math.sin(ang), cy + (R_dc - tl) * math.sin(ang)],
                     color=C_INK, lw=(0.82 if is_m else 0.50))
        if is_m:
            ax_main.text((R_dc - tl - 0.26) * math.cos(ang), cy + (R_dc - tl - 0.26) * math.sin(ang),
                         _rm(i), ha="center", va="center", fontsize=10.8, color=C_BLUE)

    pf = _ohm_frac(ptr_ohm)
    pang = math.radians(ang_L - pf * (ang_L - ang_R))
    px, py = (R_ohm + 0.20) * math.cos(pang), cy + (R_ohm + 0.20) * math.sin(pang)
    piv_y = 0.25
    ts = (piv_y - cy) / (py - cy)
    sx = px * ts
    ax_main.annotate("", xy=(px, py), xytext=(sx, piv_y),
                     arrowprops=dict(arrowstyle=TB_ARROW, color=C_ROSE, lw=1.15, mutation_scale=13))
    ax_main.add_patch(Circle((sx, piv_y), 0.08, facecolor=C_INK, edgecolor=C_INK, zorder=5))
    if ptr_label:
        ax_main.text(px * 0.72 + 0.26, py * 0.70, ptr_label, fontsize=12.8, color=C_ROSE)

    if ax_zoom is not None:
        ax_zoom.set_axis_off()
        cx_z = R_ohm * math.cos(pang)
        cy_z = cy + R_ohm * math.sin(pang)
        ax_zoom.set_xlim(cx_z - 1.20, cx_z + 1.20)
        ax_zoom.set_ylim(cy_z - 1.38, cy_z + 1.28)
        bg_z = FancyBboxPatch((cx_z - 1.12, cy_z - 1.28), 2.24, 2.46, boxstyle="round,pad=0.03,rounding_size=0.16",
                              facecolor=C_ZOOM_BG, edgecolor=C_ROSE, lw=0.95, linestyle="--")
        ax_zoom.add_patch(bg_z)
        for R_a in (R_ohm, R_dc):
            arc_p = Arc((0, cy), 2 * R_a, 2 * R_a, angle=0, theta1=ang_R, theta2=ang_L, color=C_INK, lw=1.0)
            ax_zoom.add_patch(arc_p)
            arc_p.set_clip_path(bg_z)
        for rv in sorted(set(ohm_ticks)):
            fr = _ohm_frac(rv)
            ang = math.radians(ang_L - fr * (ang_L - ang_R))
            is_lbl = any(abs(rv - lv) < 1e-6 for lv in ohm_labels)
            tl = 0.30 if is_lbl else 0.18
            ln, = ax_zoom.plot([R_ohm * math.cos(ang), (R_ohm + tl) * math.cos(ang)],
                               [cy + R_ohm * math.sin(ang), cy + (R_ohm + tl) * math.sin(ang)],
                               color=C_INK, lw=(1.0 if is_lbl else 0.68))
            ln.set_clip_path(bg_z)
            if is_lbl:
                xt, yt = (R_ohm + tl + 0.26) * math.cos(ang), cy + (R_ohm + tl + 0.26) * math.sin(ang)
                if (cx_z - 1.00) <= xt <= (cx_z + 1.00) and (cy_z - 1.18) <= yt <= (cy_z + 0.78):
                    ax_zoom.text(xt, yt, _rm(int(rv)), ha="center", va="center", fontsize=13.5, color=C_INK)
        for i in range(51):
            fr = i / 50.0
            ang = math.radians(ang_L - fr * (ang_L - ang_R))
            is_m = (i % 10 == 0)
            is_h = (i % 5 == 0) and not is_m
            tl = 0.25 if is_m else (0.18 if is_h else 0.11)
            ln2, = ax_zoom.plot([R_dc * math.cos(ang), (R_dc - tl) * math.cos(ang)],
                                [cy + R_dc * math.sin(ang), cy + (R_dc - tl) * math.sin(ang)],
                                color=C_INK, lw=(0.95 if is_m else 0.62))
            ln2.set_clip_path(bg_z)
            if is_m:
                xt, yt = (R_dc - tl - 0.25) * math.cos(ang), cy + (R_dc - tl - 0.25) * math.sin(ang)
                if (cx_z - 1.00) <= xt <= (cx_z + 1.00) and (cy_z - 1.22) <= yt <= (cy_z + 0.78):
                    ax_zoom.text(xt, yt, _rm(i), ha="center", va="center", fontsize=12.5, color=C_BLUE)
        ptr_ln, = ax_zoom.plot([sx, px], [piv_y, py], color=C_ROSE, lw=1.35)
        ptr_ln.set_clip_path(bg_z)
        ax_zoom.text(cx_z, cy_z + 0.96, "指针处局部放大", ha="center", va="center", fontsize=12.2, color=C_ROSE)


def style_mm_grid(ax, xlim, ylim, x_major, y_major, x_sub=5, y_sub=5, xlabel="", ylabel=""):
    ax.set_xlim(*xlim)
    ax.set_ylim(*ylim)
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    for sp in ("left", "bottom"):
        ax.spines[sp].set_linewidth(1.0)
        ax.spines[sp].set_color(C_INK)

    import numpy as np
    xmaj = np.arange(xlim[0], xlim[1] + 1e-9, x_major)
    ymaj = np.arange(ylim[0], ylim[1] + 1e-9, y_major)
    xmin = np.arange(xlim[0], xlim[1] + 1e-9, x_major / x_sub)
    ymin = np.arange(ylim[0], ylim[1] + 1e-9, y_major / y_sub)

    ax.set_xticks(xmaj)
    ax.set_yticks(ymaj)
    ax.set_xticks(xmin, minor=True)
    ax.set_yticks(ymin, minor=True)
    ax.grid(which="major", color=C_GRID_MAJ, lw=0.78, alpha=0.90)
    ax.grid(which="minor", color=C_GRID_MIN, lw=0.50, alpha=0.85)
    ax.tick_params(axis="both", which="major", labelsize=12.0, length=3.5, width=0.85, colors=C_INK)
    ax.tick_params(axis="both", which="minor", length=0)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=12.8, color=C_INK)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=12.8, color=C_INK)
