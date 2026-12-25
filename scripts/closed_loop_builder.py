# -*- coding: utf-8 -*-
"""
yilun-xuean-public 闭环排版与人教版教科书风格绘图底层引擎（通用脱敏版，跨平台自适应）
支持：
1. 通用标准 A4 底板（版芯净宽 17.0 cm）与自定义校名/学年 + 5 种页眉自动切换
2. 2019 人教版教科书低饱和色板与 2x 超采样 300 DPI 抗锯齿几何绘图原语
3. Word / WPS / LibreOffice 全兼容原生 OMML 分式/根号排版（含 m:degHide m:val="1"）
4. 通栏柔和主题色框、首行通栏双列图文卡、紧凑虚线提示框与满版芯高清题图决议器
"""
from pathlib import Path
import copy, json, math, os, re, shutil, subprocess, sys

from PIL import Image, ImageDraw, ImageFont, ImageChops
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SKILL_ROOT = Path(__file__).resolve().parent.parent
TPL_DEFAULT = SKILL_ROOT / 'assets' / '通用A4闭环底板.docx'
PROFILE_PATH = SKILL_ROOT / 'config_profile.json'


def load_profile():
    if PROFILE_PATH.exists():
        try:
            return json.loads(PROFILE_PATH.read_text(encoding='utf-8'))
        except Exception:
            pass
    return {}


# ==============================================================================
# 1. PEP 2019 教科书色板与抗锯齿绘图原语 (2x 超采样 → 300 DPI)
# ==============================================================================
BG = (255, 255, 255)
C_INK = (30, 34, 40)
C_TEAL = (20, 118, 138)        # 磁感线 / 场线 / 辅助主色
C_B_CROSS = (32, 142, 122)     # 教材磁场青绿色裸×/·
C_GRID = (192, 226, 236)       # 教科书青色坐标网格
C_ROSE = (198, 52, 92)         # 受力箭头 / 电流箭头 / 矢量合成主色
C_N_RED = (212, 72, 68)        # 磁极 N 红
C_S_BLUE = (62, 126, 196)      # 磁极 S 蓝
C_RES_FILL = (252, 232, 208)   # 导体棒 / 元件淡橙填充
C_RES_EDGE = (168, 106, 52)    # 暖棕边框
C_PLANE_YEL = (253, 244, 214)  # 淡黄参考平面 / 斜面填充
C_METER_FILL = (242, 249, 252) # 电表 / 电动机浅青填充
C_MINUS = (24, 126, 96)
C_GRAY = (115, 124, 134)
C_LIGHT_FILL = (236, 244, 248)


def _pick_font(candidates):
    for p in candidates:
        if Path(p).exists():
            return p
    return None


FONT_CN = _pick_font([
    '/System/Library/Fonts/Supplemental/Songti.ttc',
    '/System/Library/Fonts/STSong.ttf',
    'C:/Windows/Fonts/simsun.ttc',
    'C:/Windows/Fonts/simsunb.ttf',
    '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc',
    '/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc',
])
FONT_CN_BD = _pick_font([
    '/System/Library/Fonts/STHeiti Medium.ttc',
    '/System/Library/Fonts/PingFang.ttc',
    'C:/Windows/Fonts/simhei.ttf',
    'C:/Windows/Fonts/msyhbd.ttc',
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc',
]) or FONT_CN
FONT_EN = _pick_font([
    '/System/Library/Fonts/Supplemental/Times New Roman.ttf',
    'C:/Windows/Fonts/times.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf',
])
FONT_IT = _pick_font([
    '/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf',
    'C:/Windows/Fonts/timesi.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf',
]) or FONT_EN
FONT_BD = _pick_font([
    '/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf',
    'C:/Windows/Fonts/timesbd.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf',
]) or FONT_EN


def fnt(path, sz):
    if path and str(path).endswith('Songti.ttc'):
        try:
            return ImageFont.truetype(path, sz, index=6)
        except Exception:
            pass
    if path:
        try:
            return ImageFont.truetype(path, sz)
        except Exception:
            pass
    return ImageFont.load_default()


def new_canvas(w=1200, h=780):
    im = Image.new('RGB', (w, h), BG)
    d = ImageDraw.Draw(im)
    return im, d


def save_aa(im, out_path, pad=22, min_px_w=None):
    """裁剪多余白边并抗锯齿保存（内置高清像素底线保护，杜绝小画布被砍半成模糊微缩图）"""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    bg = Image.new('RGB', im.size, BG)
    diff = ImageChops.difference(im, bg)
    bbox = diff.getbbox()
    if bbox:
        x1 = max(0, bbox[0] - pad)
        y1 = max(0, bbox[1] - pad)
        x2 = min(im.width, bbox[2] + pad)
        y2 = min(im.height, bbox[3] + pad)
        im = im.crop((x1, y1, x2, y2))
    w, h = im.size
    aspect = w / max(1, h)
    floor_w = min_px_w or (1350 if aspect >= 1.80 else (920 if aspect >= 1.15 else 740))
    if w // 2 >= floor_w:
        out_w, out_h = max(1, w // 2), max(1, h // 2)
    elif w >= floor_w:
        out_w = floor_w
        out_h = max(1, int(round(h * (floor_w / w))))
    else:
        out_w, out_h = w, h
    out = im.resize((out_w, out_h), Image.Resampling.LANCZOS) if (out_w, out_h) != (w, h) else im
    out.save(str(out_path), dpi=(300, 300))
    return str(out_path)


def draw_slender_arrow(d, x1, y1, x2, y2, fill=C_INK, lw=3, head_len=30, head_w=8):
    ang = math.atan2(y2 - y1, x2 - x1)
    bx = x2 - head_len * 0.82 * math.cos(ang)
    by = y2 - head_len * 0.82 * math.sin(ang)
    d.line((x1, y1, bx, by), fill=fill, width=lw)
    nx, ny = -math.sin(ang), math.cos(ang)
    p1 = (x2, y2)
    p2 = (x2 - head_len * math.cos(ang) + head_w * nx, y2 - head_len * math.sin(ang) + head_w * ny)
    p3 = (x2 - head_len * math.cos(ang) - head_w * nx, y2 - head_len * math.sin(ang) - head_w * ny)
    d.polygon([p1, p2, p3], fill=fill)


def draw_dashed(d, x1, y1, x2, y2, fill=C_GRAY, lw=2, dash=16, gap=11):
    L = math.hypot(x2 - x1, y2 - y1)
    if L < 1:
        return
    ux, uy = (x2 - x1) / L, (y2 - y1) / L
    s = 0.0
    while s < L:
        e = min(L, s + dash)
        d.line((x1 + ux * s, y1 + uy * s, x1 + ux * e, y1 + uy * e), fill=fill, width=lw)
        s += dash + gap


def draw_bfield_mark(d, cx, cy, into_page=True, arm=15, lw=3, col=C_B_CROSS):
    if into_page:
        d.line((cx - arm, cy - arm, cx + arm, cy + arm), fill=col, width=lw)
        d.line((cx - arm, cy + arm, cx + arm, cy - arm), fill=col, width=lw)
    else:
        r = max(5, arm // 3)
        d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=col)


def draw_wire_section(d, cx, cy, r=32, into_page=True, fill=C_RES_FILL, edge=C_INK, lw=3):
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=fill, outline=edge, width=lw)
    if into_page:
        a = int(r * 0.54)
        d.line((cx - a, cy - a, cx + a, cy + a), fill=edge, width=lw)
        d.line((cx - a, cy + a, cx + a, cy - a), fill=edge, width=lw)
    else:
        dr = max(5, int(r * 0.20))
        d.ellipse((cx - dr, cy - dr, cx + dr, cy + dr), fill=edge)


def draw_circle_meter(d, cx, cy, r=46, sym='A', sub=None):
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=C_METER_FILL, outline=C_INK, width=3)
    sz = max(30, int(round(r * 1.22)))
    f_main = fnt(FONT_EN, sz)
    b = d.textbbox((0, 0), sym, font=f_main)
    th = b[3] - b[1]
    ty = int(round(cy - th / 2.0 - b[1])) - (3 if sub else 0)
    draw_sym(d, cx, ty, sym, sub, sz=sz, italic=False)


def draw_sym(d, x, y, sym, sub=None, sz=68, anchor_x='center', fill=C_INK, italic=True, sub_italic=False):
    f_main = fnt(FONT_IT if italic else FONT_EN, sz)
    has_cn_sub = bool(sub and re.search(r'[\u4e00-\u9fff]', sub))
    sub_sz = max(34, int(round(sz * (0.70 if has_cn_sub else 0.72))))
    f_sub = fnt(FONT_CN if has_cn_sub else (FONT_IT if sub_italic else FONT_EN), sub_sz)
    b1 = d.textbbox((0, 0), sym, font=f_main)
    w1 = b1[2] - b1[0]
    w2 = 0
    if sub:
        b2 = d.textbbox((0, 0), sub, font=f_sub)
        w2 = b2[2] - b2[0] + 3
    tot = w1 + w2
    sx = x - tot // 2 if anchor_x == 'center' else (x - tot if anchor_x == 'right' else x)
    d.text((sx, y), sym, font=f_main, fill=fill)
    if sub:
        d.text((sx + w1 + 3, y + int(sz * (0.30 if has_cn_sub else 0.34))), sub, font=f_sub, fill=fill)


def draw_cn(d, x, y, txt, sz=60, anchor_x='center', fill=C_INK, bold=False):
    fn = fnt(FONT_CN_BD if bold else FONT_CN, sz)
    b = d.textbbox((0, 0), txt, font=fn)
    w = b[2] - b[0]
    sx = x - w // 2 if anchor_x == 'center' else (x - w if anchor_x == 'right' else x)
    d.text((sx, y), txt, font=fn, fill=fill)


# ==============================================================================
# 2. Word OMML 与段落排版工具（兼容 Microsoft Word / WPS / LibreOffice）
# ==============================================================================
EA = '宋体'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
NB = '\u2060'
MATH_SPECIAL_RE = re.compile(r'([⊥∥≪≫∞→∝×·°∠≤≥⇒]+)')

ARG_PAT = r'((?:[^,()]+|\([^()]*\))+)'
DEN_PAT = r'((?:[^()]+|\([^()]*\))+)'
TOK = re.compile(
    rf'SQRTFRAC\({ARG_PAT},{DEN_PAT}\)'
    rf'|SQRT\({DEN_PAT}\)'
    rf'|FRAC\({ARG_PAT},{DEN_PAT}\)'
    r'|\$([^$]+)\$'
    r'|_\{([^}]+)\}'
    r'|\^\{([^}]+)\}'
    r'|\*\*([^*]+)\*\*'
)


def _sub_segments(base_char, sub_str):
    if base_char == 'R' and sub_str in ('A', 'V', 'g', 'Ω', '0'):
        return [(sub_str, False)]
    if sub_str in ('e', 'p', 'r', 'g', 'm', 'M', 'Ω', '0', '1', '2', '3', '4', '⊥', '∥', '安', '合', '压', '入', '出', '热', '近', '远', '外', '效', 'N', 'S'):
        return [(sub_str, False)]
    if re.search(r'[\u4e00-\u9fff]', sub_str):
        return [(sub_str, False)]
    out = []
    for seg in re.findall(r'[A-Za-z]+|[^A-Za-z]+', sub_str):
        out.append((seg, bool(re.match(r'^[A-Za-z]+$', seg))))
    return out


def _add_single_run(p, text, fname='Times New Roman', italic=False, sub=False, sup=False, bold=False, size=11.5, color='000000', east_asia=None):
    if not text:
        return None
    r = p.add_run(text)
    rp = r._element.get_or_add_rPr()
    rf = OxmlElement('w:rFonts')
    for k in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(k), fname)
    rf.set(qn('w:eastAsia'), east_asia or EA)
    rp.append(rf)
    if bold:
        rp.append(OxmlElement('w:b'))
        rp.append(OxmlElement('w:bCs'))
    if italic:
        rp.append(OxmlElement('w:i'))
    c = OxmlElement('w:color'); c.set(qn('w:val'), color); rp.append(c)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), str(int(round(size * 2)))); rp.append(sz)
    szcs = OxmlElement('w:szCs'); szcs.set(qn('w:val'), str(int(round(size * 2)))); rp.append(szcs)
    if sub or sup:
        va = OxmlElement('w:vertAlign')
        va.set(qn('w:val'), 'subscript' if sub else 'superscript')
        rp.append(va)
    lg = OxmlElement('w:lang'); lg.set(qn('w:val'), 'en-US'); lg.set(qn('w:eastAsia'), 'zh-CN'); rp.append(lg)
    return r


def add_run_styled(p, text, italic=False, sub=False, sup=False, bold=False, size=11.5, color='000000', east_asia=None):
    if '__' in text:
        text = re.sub(r'_{2,}', lambda m: NB.join(m.group(0)), text)
    if '⊥' in text or '∥' in text:
        text = re.sub(r'\s*([⊥∥])\s*', '\u2009\\1\u2009', text)
    pos = 0
    for m in MATH_SPECIAL_RE.finditer(text):
        if m.start() > pos:
            _add_single_run(p, text[pos:m.start()], fname='Times New Roman', italic=italic, sub=sub, sup=sup, bold=bold, size=size, color=color, east_asia=east_asia)
        _add_single_run(p, m.group(1), fname='Times New Roman', italic=False, sub=sub, sup=sup, bold=bold, size=size, color=color, east_asia=east_asia)
        pos = m.end()
    if pos < len(text):
        _add_single_run(p, text[pos:], fname='Times New Roman', italic=italic, sub=sub, sup=sup, bold=bold, size=size, color=color, east_asia=east_asia)


def _append_single_mr(parent, txt, italic=False, size=11.0, color='000000'):
    mr = OxmlElement('m:r')
    mrpr = OxmlElement('m:rPr')
    if not italic:
        mrpr.append(OxmlElement('m:nor'))
    msty = OxmlElement('m:sty')
    msty.set(qn('m:val'), 'i' if italic else 'p')
    mrpr.append(msty)
    mr.append(mrpr)
    wrpr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    for k in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(k), 'Times New Roman')
    rf.set(qn('w:eastAsia'), EA)
    wrpr.append(rf)
    if italic:
        wrpr.append(OxmlElement('w:i'))
    c = OxmlElement('w:color'); c.set(qn('w:val'), color); wrpr.append(c)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), str(int(round(size * 2)))); wrpr.append(sz)
    szcs = OxmlElement('w:szCs'); szcs.set(qn('w:val'), str(int(round(size * 2)))); wrpr.append(szcs)
    mr.append(wrpr)
    mt = OxmlElement('m:t'); mt.set(XML_SPACE, 'preserve'); mt.text = txt; mr.append(mt)
    parent.append(mr)


OMML_TOK = re.compile(
    r'SQRT\(([^()]+)\)'
    r'|(\([^()]+\))\^\{([^}]+)\}'
    r'|([A-Za-zεφθρηπαβμΦΔ])\s*_\{([^}]+)\}\^\{([^}]+)\}'
    r'|([A-Za-zεφθρηπαβμΦΔ])\s*_\{([^}]+)\}'
    r'|([A-Za-z0-9)])\^\{([^}]+)\}'
    r'|(sin|cos|tan)'
    r'|([A-Za-zεφθρηπαβμΦΔ])'
    r'|([^A-Za-zεφθρηπαβμΦΔ_^()]+|[()])'
)


def make_omml_part(container, expr_str, size=11.0, color='000000'):
    for tm in OMML_TOK.finditer(expr_str):
        sq_in, grp_p, sup_gp, b_ss, sub_ss, sup_ss, b_s, sub_s, b_p, sup_p, trig, word, sym = tm.groups()
        sub_sz = max(8.0, size - 2.0)
        if sq_in is not None:
            rad = OxmlElement('m:rad')
            rp = OxmlElement('m:radPr'); dh = OxmlElement('m:degHide'); dh.set(qn('m:val'), '1'); rp.append(dh)
            rad.append(rp); rad.append(OxmlElement('m:deg'))
            me = OxmlElement('m:e'); make_omml_part(me, sq_in, size=size, color=color)
            rad.append(me); container.append(rad)
        elif grp_p is not None:
            el = OxmlElement('m:sSup')
            me = OxmlElement('m:e'); make_omml_part(me, grp_p, size=size, color=color)
            msup = OxmlElement('m:sup'); _append_single_mr(msup, sup_gp, italic=False, size=sub_sz, color=color)
            el.append(me); el.append(msup); container.append(el)
        elif b_ss is not None:
            el = OxmlElement('m:sSubSup')
            me = OxmlElement('m:e'); _append_single_mr(me, b_ss, italic=True, size=size, color=color)
            msub = OxmlElement('m:sub')
            for s_txt, s_it in _sub_segments(b_ss, sub_ss):
                _append_single_mr(msub, s_txt, italic=s_it, size=sub_sz, color=color)
            msup = OxmlElement('m:sup'); _append_single_mr(msup, sup_ss, italic=False, size=sub_sz, color=color)
            el.append(me); el.append(msub); el.append(msup); container.append(el)
        elif b_s is not None:
            el = OxmlElement('m:sSub')
            me = OxmlElement('m:e'); _append_single_mr(me, b_s, italic=True, size=size, color=color)
            msub = OxmlElement('m:sub')
            for s_txt, s_it in _sub_segments(b_s, sub_s):
                _append_single_mr(msub, s_txt, italic=s_it, size=sub_sz, color=color)
            el.append(me); el.append(msub); container.append(el)
        elif b_p is not None:
            el = OxmlElement('m:sSup')
            me = OxmlElement('m:e'); _append_single_mr(me, b_p, italic=bool(re.match(r'[A-Za-z]', b_p)), size=size, color=color)
            msup = OxmlElement('m:sup'); _append_single_mr(msup, sup_p, italic=False, size=sub_sz, color=color)
            el.append(me); el.append(msup); container.append(el)
        elif trig is not None:
            _append_single_mr(container, trig, italic=False, size=size, color=color)
        elif word is not None:
            _append_single_mr(container, word, italic=(word not in ('π', 'Δ')), size=size, color=color)
        elif sym is not None:
            _append_single_mr(container, sym, italic=False, size=size, color=color)


def build_omml_frac_node(num_str, den_str, size=10.5, color='000000'):
    mf = OxmlElement('m:f')
    num = OxmlElement('m:num'); den = OxmlElement('m:den')
    make_omml_part(num, num_str, size=size, color=color)
    make_omml_part(den, den_str, size=size, color=color)
    mf.append(num); mf.append(den)
    return mf


def add_omml_frac(p, num_str, den_str, size=10.5, color='000000'):
    om = OxmlElement('m:oMath')
    om.append(build_omml_frac_node(num_str, den_str, size=size, color=color))
    p._p.append(om)


def add_omml_sqrt_frac(p, num_str, den_str, size=10.5, color='000000'):
    om = OxmlElement('m:oMath')
    rad = OxmlElement('m:rad')
    rp = OxmlElement('m:radPr'); dh = OxmlElement('m:degHide'); dh.set(qn('m:val'), '1'); rp.append(dh)
    rad.append(rp); rad.append(OxmlElement('m:deg'))
    me = OxmlElement('m:e'); me.append(build_omml_frac_node(num_str, den_str, size=size, color=color))
    rad.append(me); om.append(rad); p._p.append(om)


def add_omml_sqrt(p, expr_str, size=10.5, color='000000'):
    om = OxmlElement('m:oMath')
    rad = OxmlElement('m:rad')
    rp = OxmlElement('m:radPr'); dh = OxmlElement('m:degHide'); dh.set(qn('m:val'), '1'); rp.append(dh)
    rad.append(rp); rad.append(OxmlElement('m:deg'))
    me = OxmlElement('m:e'); make_omml_part(me, expr_str, size=size, color=color)
    rad.append(me); om.append(rad); p._p.append(om)


def write_markup(p, text, size=11.5, bold=False, color='000000', east_asia=None):
    pos = 0
    last_italic_char = ''
    for m in TOK.finditer(text):
        if m.start() > pos:
            add_run_styled(p, text[pos:m.start()], bold=bold, size=size, color=color, east_asia=east_asia)
            last_italic_char = ''
        sqf_n, sqf_d, sq_e, f_n, f_d, it, sb, sp, bd = m.groups()
        if sqf_n is not None:
            add_omml_sqrt_frac(p, sqf_n, sqf_d, size=size - 0.8, color=color)
            last_italic_char = ''
        elif sq_e is not None:
            add_omml_sqrt(p, sq_e, size=size - 0.5, color=color)
            last_italic_char = ''
        elif f_n is not None:
            add_omml_frac(p, f_n, f_d, size=size - 0.5, color=color)
            last_italic_char = ''
        elif it is not None:
            nxt = text[m.end():m.end() + 2]
            suffix = NB if nxt in ('_{', '^{') else ''
            add_run_styled(p, it + suffix, italic=True, bold=bold, size=size, color=color, east_asia=east_asia)
            last_italic_char = it[-1] if it else ''
        elif sb is not None:
            for s_txt, s_it in _sub_segments(last_italic_char, sb):
                add_run_styled(p, s_txt, italic=s_it, sub=True, bold=bold, size=size, color=color, east_asia=east_asia)
            last_italic_char = ''
        elif sp is not None:
            pad = '\u200a' if (last_italic_char and last_italic_char.isupper()) else ''
            add_run_styled(p, pad + sp, sup=True, bold=bold, size=size, color=color, east_asia=east_asia)
            last_italic_char = ''
        elif bd is not None:
            write_markup(p, bd, size=size, bold=True, color=color, east_asia=east_asia)
            last_italic_char = ''
        pos = m.end()
    if pos < len(text):
        add_run_styled(p, text[pos:], bold=bold, size=size, color=color, east_asia=east_asia)


# ==============================================================================
# 3. 通用 A4 模板初始化与卡片/浮动图构建工具
# ==============================================================================
def get_title_prototypes(tpl_path=None):
    tmp = Document(str(tpl_path or TPL_DEFAULT))
    kids = list(tmp.element.body)
    return copy.deepcopy(kids[0]), copy.deepcopy(kids[1]), copy.deepcopy(kids[2])


PROTO_T0, PROTO_T1, PROTO_T2 = get_title_prototypes()


def set_para_text_and_font(p_el, text, east_asia=None):
    for rf in p_el.iter(qn('w:rFonts')):
        if east_asia:
            rf.set(qn('w:eastAsia'), east_asia)
    ts = list(p_el.iter(qn('w:t')))
    for t in ts:
        t.text = ''
    if ts:
        ts[0].text = text


def build_header_text(header_kind: str, school_name: str = '', term: str = '高三物理') -> str:
    prefix = f"{school_name.strip()} " if school_name and school_name.strip() else ""
    base = f"{prefix}{term.strip()}".strip() or "高三物理"
    if header_kind == '学案':
        return f"{base}一轮复习学案        班级：________    姓名：________"
    if header_kind == '作业纸':
        return f"{base}一轮复习作业纸      班级：________    姓名：________"
    if header_kind == '作业纸答案':
        return f"{base}一轮复习作业纸（参考答案）"
    if header_kind == '周末作业':
        return f"{base}一轮复习周末作业    班级：________    姓名：________"
    if header_kind == '周末作业答案':
        return f"{base}一轮复习周末作业（参考答案）"
    return f"{base}一轮复习        班级：________    姓名：________"


def init_school_doc(unit_title, lecture_title, doc_subtitle=None, header_kind='学案', school_name=None, term=None):
    prof = load_profile()
    sc = prof.get('school_name', '') if school_name is None else school_name
    tm = prof.get('term', '高三物理') if term is None else term
    doc = Document(str(TPL_DEFAULT))
    csc = doc.settings.element.find(qn('w:characterSpacingControl'))
    if csc is not None:
        csc.set(qn('w:val'), 'doNotCompress')
    hdr_str = build_header_text(header_kind, school_name=sc, term=tm)
    for sec in doc.sections:
        for hp in sec.header.paragraphs:
            if hp.runs:
                hp.runs[0].text = hdr_str
                for extra_r in hp.runs[1:]:
                    extra_r.text = ''
    body = doc.element.body
    for el in list(body)[:-1]:
        body.remove(el)
    sect_pr = body.find(qn('w:sectPr'))
    t0 = copy.deepcopy(PROTO_T0)
    t1 = copy.deepcopy(PROTO_T1)
    set_para_text_and_font(t0, unit_title)
    set_para_text_and_font(t1, lecture_title)
    sect_pr.addprevious(t0)
    sect_pr.addprevious(t1)
    if doc_subtitle:
        t2 = copy.deepcopy(PROTO_T2)
        set_para_text_and_font(t2, doc_subtitle)
        sect_pr.addprevious(t2)
    return doc


def add_para(doc_or_cell, text='', size=11.5, bold=False, color='000000',
             before=0, after=45, line=256, left_dxa=0, first_dxa=0,
             align='left', keep_next=False, page_break_before=False, east_asia=None):
    p = doc_or_cell.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    if page_break_before:
        pPr.append(OxmlElement('w:pageBreakBefore'))
    if keep_next:
        pPr.append(OxmlElement('w:keepNext'))
    pPr.append(OxmlElement('w:keepLines'))
    sn = OxmlElement('w:snapToGrid'); sn.set(qn('w:val'), '0'); pPr.append(sn)
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:before'), str(before)); sp.set(qn('w:after'), str(after))
    sp.set(qn('w:line'), str(line)); sp.set(qn('w:lineRule'), 'auto')
    pPr.append(sp)
    ind = OxmlElement('w:ind'); ind.set(qn('w:left'), str(left_dxa)); ind.set(qn('w:firstLine'), str(first_dxa)); pPr.append(ind)
    jc = OxmlElement('w:jc'); jc.set(qn('w:val'), align); pPr.append(jc)
    if text:
        write_markup(p, text, size=size, bold=bold, color=color, east_asia=east_asia)
    return p


def add_section_banner(doc, title_txt, right_note='', fill='EBF2F8', border_col='1F5FA8', text_col='164A84', before=80, after=45):
    tbl = doc.add_table(rows=1, cols=1)
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement('w:tblW'); tblW.set(qn('w:w'), '9638'); tblW.set(qn('w:type'), 'dxa'); tblPr.append(tblW)
    sp = OxmlElement('w:tblCellMar')
    for k, v in (('top', '42'), ('bottom', '42'), ('left', '110'), ('right', '90')):
        el = OxmlElement(f'w:{k}'); el.set(qn('w:w'), v); el.set(qn('w:type'), 'dxa'); sp.append(el)
    tblPr.append(sp)
    bds = OxmlElement('w:tblBorders')
    for bname in ('top', 'bottom', 'right', 'insideH', 'insideV'):
        b = OxmlElement(f'w:{bname}'); b.set(qn('w:val'), 'none'); bds.append(b)
    bl = OxmlElement('w:left'); bl.set(qn('w:val'), 'single'); bl.set(qn('w:sz'), '24'); bl.set(qn('w:color'), border_col); bds.append(bl)
    tblPr.append(bds)

    c = tbl.cell(0, 0)
    tcPr = c._tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW'); tcW.set(qn('w:w'), '9638'); tcW.set(qn('w:type'), 'dxa'); tcPr.append(tcW)
    shd = OxmlElement('w:shd'); shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill); tcPr.append(shd)

    p = c.paragraphs[0]
    pPr = p._p.get_or_add_pPr()
    pPr.append(OxmlElement('w:keepNext'))
    s_el = OxmlElement('w:spacing'); s_el.set(qn('w:before'), '0'); s_el.set(qn('w:after'), '0'); s_el.set(qn('w:line'), '240'); s_el.set(qn('w:lineRule'), 'auto'); pPr.append(s_el)
    write_markup(p, title_txt, size=11.5, bold=True, color=text_col, east_asia='黑体')
    if right_note:
        write_markup(p, '　' + right_note, size=10.0, bold=False, color='4A5568')
    add_para(doc, '', size=2, before=0, after=12, line=24, keep_next=True)
    return tbl


def add_boxed_block(doc, lines, fill='FDF8F2', border_col='C98A4B', border_style='dashed', sz_border='6', font_sz=10.5, line_sp=238, pad_v=48):
    tbl = doc.add_table(rows=1, cols=1)
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement('w:tblW'); tblW.set(qn('w:w'), '9638'); tblW.set(qn('w:type'), 'dxa'); tblPr.append(tblW)
    cm = OxmlElement('w:tblCellMar')
    for k, v in (('top', str(pad_v)), ('bottom', str(pad_v)), ('left', '110'), ('right', '110')):
        el = OxmlElement(f'w:{k}'); el.set(qn('w:w'), v); el.set(qn('w:type'), 'dxa'); cm.append(el)
    tblPr.append(cm)
    bds = OxmlElement('w:tblBorders')
    for bname in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement(f'w:{bname}'); b.set(qn('w:val'), border_style); b.set(qn('w:sz'), sz_border); b.set(qn('w:color'), border_col); bds.append(b)
    tblPr.append(bds)

    row = tbl.rows[0]
    row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    c = tbl.cell(0, 0)
    tcPr = c._tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW'); tcW.set(qn('w:w'), '9638'); tcW.set(qn('w:type'), 'dxa'); tcPr.append(tcW)
    if fill:
        shd = OxmlElement('w:shd'); shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill); tcPr.append(shd)

    c._tc.remove(c.paragraphs[0]._p)
    for idx, item in enumerate(lines):
        txt, col, bld = item if isinstance(item, tuple) else (item, '000000', False)
        is_last = (idx == len(lines) - 1)
        add_para(c, txt, size=font_sz, bold=bld, color=col, before=0, after=(0 if is_last else 24), line=line_sp)
    add_para(doc, '', size=2, before=0, after=12, line=24)
    return tbl


def add_fullwidth_tinted_card(doc, border_col='81C784', fill='F4FBF4', vpad=34):
    tbl = doc.add_table(rows=1, cols=1)
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement('w:tblW'); tblW.set(qn('w:w'), '9638'); tblW.set(qn('w:type'), 'dxa'); tblPr.append(tblW)
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    cm = OxmlElement('w:tblCellMar')
    for k, v in (('top', str(vpad)), ('bottom', str(vpad)), ('left', '95'), ('right', '95')):
        el = OxmlElement(f'w:{k}'); el.set(qn('w:w'), v); el.set(qn('w:type'), 'dxa'); cm.append(el)
    tblPr.append(cm)
    bds = OxmlElement('w:tblBorders')
    for bname in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement(f'w:{bname}')
        b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), '4'); b.set(qn('w:color'), border_col)
        bds.append(b)
    tblPr.append(bds)

    row = tbl.rows[0]
    row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    c = tbl.cell(0, 0)
    tcPr = c._tc.get_or_add_tcPr()
    for old_w in tcPr.findall(qn('w:tcW')):
        tcPr.remove(old_w)
    tcW = OxmlElement('w:tcW'); tcW.set(qn('w:w'), '9638'); tcW.set(qn('w:type'), 'dxa'); tcPr.append(tcW)
    if fill:
        shd = OxmlElement('w:shd'); shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill); tcPr.append(shd)
    c._tc.remove(c.paragraphs[0]._p)
    add_para(doc, '', size=2, before=0, after=12, line=24)
    return c


def inspect_image_meta(png_path):
    with Image.open(str(png_path)) as im:
        w, h = im.size
    return w, h, (w / max(1, h))


def resolve_fig_spec(png_path, requested_w=None, fig_pos=None, role='variant'):
    """智能题图版式与最小可读尺寸决议器（彻底消灭微缩图与窄栏塞多子图）"""
    png_path = Path(png_path)
    px_w, px_h, aspect = inspect_image_meta(png_path)
    req = float(requested_w or 0.0)
    pos_hint = (fig_pos or 'auto').strip().lower()

    if pos_hint in ('below', 'center', 'full', 'block'):
        pos = 'below'
    elif pos_hint in ('right', 'float', 'side'):
        pos = 'right'
    else:
        card_mode = role in ('q1_bridge', 'weekend')
        w_thresh = 7.4 if card_mode else 7.8
        is_multi_wide = (px_w >= 500) and (
            aspect >= (2.10 if card_mode else 2.25)
            or (req >= (5.0 if card_mode else 5.6) and aspect >= (1.75 if card_mode else 1.85))
        )
        pos = 'below' if (req >= w_thresh or is_multi_wide) else 'right'

    in_card = role in ('muti', 'self_study', 'q1_bridge')
    max_w_doc_limit = 13.8 if in_card else 14.4
    if pos == 'below':
        if aspect >= 2.20:
            floor_w = 9.8 if in_card else 10.2
        elif aspect >= 1.65:
            floor_w = 9.4 if in_card else 9.8
        else:
            floor_w = 8.8 if in_card else 9.2
        final_w = max(req, floor_w)
        final_w = min(final_w, max_w_doc_limit)
        max_h = 4.5
        if final_w / aspect > max_h:
            final_w = round(max_h * aspect, 2)
    else:
        if aspect >= 1.40:
            floor_w = 5.8 if role == 'muti' else 5.5
        elif aspect >= 0.90:
            floor_w = 5.5 if role == 'muti' else 5.2
        else:
            floor_w = max(4.6, round(4.4 * aspect, 2))
        final_w = max(req, floor_w)
        final_w = min(final_w, 7.2)
        max_h_right = 5.6
        if final_w / aspect > max_h_right:
            final_w = max(4.5, round(max_h_right * aspect, 2))

    final_w = round(final_w, 2)
    fig_h = round(final_w / aspect, 2)
    eff_dpi = px_w / max(0.1, (final_w / 2.54))
    if eff_dpi < 200:
        print(f"  [WARN: LOW-DPI FIGURE] {png_path.name}: {px_w}x{px_h}px at {final_w}cm => {eff_dpi:.0f} DPI (<200 DPI).")
    return final_w, pos, fig_h


def add_center_pic(doc_or_cell, png_path, width_cm, before=12, after=18, keep_next=False):
    p = add_para(doc_or_cell, '', size=10.5, before=before, after=after, line=240, align='center', keep_next=keep_next)
    p.add_run().add_picture(str(png_path), width=Cm(width_cm))
    return p


def add_two_col_card(doc, left_lines, fig_path, fig_w_cm=5.4, border_col='CBD5E1', fill=None, font_sz=11.0, line_sp=246, vpad=36, full_width_header=False, fig_pos='auto'):
    final_w, resolved_pos, _ = resolve_fig_spec(fig_path, fig_w_cm, fig_pos=fig_pos, role='q1_bridge')
    if resolved_pos == 'below':
        c = add_fullwidth_tinted_card(doc, border_col=(border_col or 'CBD5E1'), fill=fill, vpad=vpad)
        for idx, item in enumerate(left_lines):
            txt, col, bld = item if isinstance(item, tuple) else (item, '000000', False)
            add_para(c, txt, size=font_sz, bold=bld, color=col, before=0, after=(10 if idx == len(left_lines) - 1 else 24), line=line_sp, keep_next=(idx == 0))
        add_center_pic(c, fig_path, final_w, before=6, after=4)
        return c

    fig_w_cm = final_w
    wL = int(round((17.0 - fig_w_cm - 0.35) * 567))
    wR = 9638 - wL
    nrows = 2 if (full_width_header and len(left_lines) > 1) else 1
    tbl = doc.add_table(rows=nrows, cols=2)
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement('w:tblW'); tblW.set(qn('w:w'), '9638'); tblW.set(qn('w:type'), 'dxa'); tblPr.append(tblW)
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    cm = OxmlElement('w:tblCellMar')
    for k, v in (('top', str(vpad)), ('bottom', str(vpad)), ('left', '80'), ('right', '60')):
        el = OxmlElement(f'w:{k}'); el.set(qn('w:w'), v); el.set(qn('w:type'), 'dxa'); cm.append(el)
    tblPr.append(cm)
    bds = OxmlElement('w:tblBorders')
    for bname in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement(f'w:{bname}')
        if border_col:
            b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), '4'); b.set(qn('w:color'), border_col)
        else:
            b.set(qn('w:val'), 'none')
        bds.append(b)
    for iname in ('insideV', 'insideH'):
        iv = OxmlElement(f'w:{iname}'); iv.set(qn('w:val'), 'none'); bds.append(iv)
    tblPr.append(bds)

    body_lines = left_lines
    if nrows == 2:
        r0 = tbl.rows[0]
        r0._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        c_top = r0.cells[0].merge(r0.cells[1])
        tcPr0 = c_top._tc.get_or_add_tcPr()
        for old_w in tcPr0.findall(qn('w:tcW')):
            tcPr0.remove(old_w)
        tcW0 = OxmlElement('w:tcW'); tcW0.set(qn('w:w'), '9638'); tcW0.set(qn('w:type'), 'dxa'); tcPr0.append(tcW0)
        tcMar0 = OxmlElement('w:tcMar')
        b0 = OxmlElement('w:bottom'); b0.set(qn('w:w'), '10'); b0.set(qn('w:type'), 'dxa'); tcMar0.append(b0)
        tcPr0.append(tcMar0)
        if fill:
            shd0 = OxmlElement('w:shd'); shd0.set(qn('w:val'), 'clear'); shd0.set(qn('w:color'), 'auto'); shd0.set(qn('w:fill'), fill); tcPr0.append(shd0)
        c_top._tc.remove(c_top.paragraphs[0]._p)
        h_item = left_lines[0]
        h_txt, h_col, h_bld = h_item if isinstance(h_item, tuple) else (h_item, '000000', False)
        add_para(c_top, h_txt, size=font_sz, bold=h_bld, color=h_col, before=0, after=0, line=line_sp, keep_next=True)
        body_lines = left_lines[1:]

    row = tbl.rows[-1]
    row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    cL, cR = row.cells[0], row.cells[1]
    for cell, wd in ((cL, wL), (cR, wR)):
        tcPr = cell._tc.get_or_add_tcPr()
        for old_w in tcPr.findall(qn('w:tcW')):
            tcPr.remove(old_w)
        tcW = OxmlElement('w:tcW'); tcW.set(qn('w:w'), str(wd)); tcW.set(qn('w:type'), 'dxa'); tcPr.append(tcW)
        if nrows == 2:
            tcMar1 = OxmlElement('w:tcMar')
            t1 = OxmlElement('w:top'); t1.set(qn('w:w'), '10'); t1.set(qn('w:type'), 'dxa'); tcMar1.append(t1)
            tcPr.append(tcMar1)
        if fill:
            shd = OxmlElement('w:shd'); shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill); tcPr.append(shd)

    cL._tc.remove(cL.paragraphs[0]._p)
    for idx, item in enumerate(body_lines):
        txt, col, bld = item if isinstance(item, tuple) else (item, '000000', False)
        is_last = (idx == len(body_lines) - 1)
        add_para(cL, txt, size=font_sz, bold=bld, color=col, before=0, after=(0 if is_last else 30), line=line_sp)

    tcPrR = cR._tc.get_or_add_tcPr()
    va = OxmlElement('w:vAlign'); va.set(qn('w:val'), 'center'); tcPrR.append(va)
    pR = cR.paragraphs[0]
    pPrR = pR._p.get_or_add_pPr()
    jc = OxmlElement('w:jc'); jc.set(qn('w:val'), 'center'); pPrR.append(jc)
    spR = OxmlElement('w:spacing'); spR.set(qn('w:before'), '0'); spR.set(qn('w:after'), '0'); spR.set(qn('w:line'), '240'); spR.set(qn('w:lineRule'), 'auto'); pPrR.append(spR)
    pR.add_run().add_picture(str(fig_path), width=Cm(fig_w_cm))
    add_para(doc, '', size=2, before=0, after=12, line=24)
    return tbl


def add_float_pic(paragraph, png_path, width_cm, voff_cm=0.0):
    r = paragraph.add_run()
    r.add_picture(str(png_path), width=Cm(width_cm))
    drawing = r._element.find(qn('w:drawing'))
    inline = drawing.find(qn('wp:inline'))
    anchor = OxmlElement('wp:anchor')
    for a, v in (('distT', '0'), ('distB', '50000'), ('distL', '91440'), ('distR', '0'),
                 ('simplePos', '0'), ('relativeHeight', '251658240'), ('behindDoc', '0'),
                 ('locked', '0'), ('layoutInCell', '1'), ('allowOverlap', '0')):
        anchor.set(a, v)
    sp = OxmlElement('wp:simplePos'); sp.set('x', '0'); sp.set('y', '0'); anchor.append(sp)
    ph = OxmlElement('wp:positionH'); ph.set('relativeFrom', 'column')
    al = OxmlElement('wp:align'); al.text = 'right'; ph.append(al); anchor.append(ph)
    pv = OxmlElement('wp:positionV'); pv.set('relativeFrom', 'paragraph')
    off = OxmlElement('wp:posOffset'); off.text = str(int(Cm(voff_cm))); pv.append(off); anchor.append(pv)
    anchor.append(copy.deepcopy(inline.find(qn('wp:extent'))))
    ee = OxmlElement('wp:effectExtent')
    for a in ('l', 't', 'r', 'b'):
        ee.set(a, '0')
    anchor.append(ee)
    wrap = OxmlElement('wp:wrapSquare'); wrap.set('wrapText', 'left'); anchor.append(wrap)
    anchor.append(copy.deepcopy(inline.find(qn('wp:docPr'))))
    cnv = inline.find(qn('wp:cNvGraphicFramePr'))
    if cnv is not None:
        anchor.append(copy.deepcopy(cnv))
    anchor.append(copy.deepcopy(inline.find(qn('a:graphic'))))
    drawing.remove(inline); drawing.append(anchor)


def _find_soffice():
    for cand in (
        shutil.which('soffice'),
        shutil.which('libreoffice'),
        '/opt/homebrew/bin/soffice',
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',
        'C:/Program Files/LibreOffice/program/soffice.exe',
    ):
        if cand and Path(cand).exists():
            return str(cand)
    return None


def export_pdf_lo(docx_path, tag='chk'):
    docx_path = Path(docx_path)
    soffice = _find_soffice()
    if not soffice:
        print(f"  [INFO] 未检测到 LibreOffice (soffice)，已保存 Word：{docx_path.name}（可直接在 Word/WPS 中另存为 PDF）")
        return docx_path.with_suffix('.pdf'), 0
    prof = Path(f'/tmp/lo_pub_{tag}')
    if prof.exists():
        shutil.rmtree(prof, ignore_errors=True)
    subprocess.run(
        [soffice, f'-env:UserInstallation=file://{prof}', '--headless', '--convert-to', 'pdf', '--outdir', str(docx_path.parent), str(docx_path)],
        check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE
    )
    shutil.rmtree(prof, ignore_errors=True)
    pdf_path = docx_path.with_suffix('.pdf')
    pages = len(re.findall(rb'/Type\s*/Page\b', pdf_path.read_bytes()))
    return pdf_path, pages
