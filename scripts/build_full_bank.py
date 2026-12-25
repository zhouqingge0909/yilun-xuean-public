# -*- coding: utf-8 -*-
"""
生成 `1-<讲名>·例题习题全库整合（分类+定级+删留台账）.docx`
原样克隆备课组既有复习讲义 / 本讲备选习题库 Word 全部段落（保留原生 EQ 域代码分式/根号与内嵌原图），并在每题题首自动注入四色去向标签。
"""
import copy, re
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
NUM_RE = re.compile(r'^\s*(\d+\s*[.．]|典例\s*\d+|例\s*\d+)')
BANNER = {(72, 21), (66, 12), (78, 8)}


def is_banner(el):
    for s in el.iter():
        if s.tag.endswith('}shape') and s.get('style'):
            st = dict(kv.split(':') for kv in s.get('style').split(';') if ':' in kv)
            try:
                w = round(float(st.get('width', '0').replace('pt', '')))
                h = round(float(st.get('height', '0').replace('pt', '')))
                if (w, h) in BANNER or (w > 300 and h < 20):
                    return True
            except ValueError:
                pass
    return False


def clone_el(el, src_part, dst_part):
    c = copy.deepcopy(el)
    for x in c.iter():
        for a in list(x.attrib):
            if a.startswith(R_NS) and x.get(a) in src_part.rels:
                rel = src_part.rels[x.get(a)]
                if 'image' in rel.reltype:
                    _, rid = dst_part.get_or_add_image(rel.target_part.blob)
                    x.set(a, rid)
    return c


def make_run(text, bold=False, color=None, size_pt=10.5):
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), 'Times New Roman'); rf.set(qn('w:hAnsi'), 'Times New Roman'); rf.set(qn('w:eastAsia'), '宋体')
    rPr.append(rf)
    if bold:
        rPr.append(OxmlElement('w:b'))
    if color:
        c = OxmlElement('w:color'); c.set(qn('w:val'), color); rPr.append(c)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), str(int(size_pt * 2))); rPr.append(sz)
    r.append(rPr)
    t = OxmlElement('w:t'); t.text = text; r.append(t)
    return r


def strip_old_num(p_el):
    acc = ''
    runs = [ch for ch in p_el if ch.tag == qn('w:r')]
    for r in runs:
        ts = [t for t in r if t.tag == qn('w:t')]
        if not ts:
            break
        acc += ''.join(t.text or '' for t in ts)
        m = NUM_RE.match(acc)
        if m:
            rest = acc[m.end():]
            idx = runs.index(r)
            for rr in runs[:idx]:
                p_el.remove(rr)
            ts[0].text = rest.lstrip()
            for t in ts[1:]:
                t.text = ''
            return
        if len(acc) > 12:
            return


def inject_prefix(p_el, num, stars, name, status_txt, status_col):
    strip_old_num(p_el)
    ins = 0
    for idx, ch in enumerate(p_el):
        if ch.tag == qn('w:pPr'):
            ins = idx + 1
            break
    star_s = '★' * stars + ' '
    tag_s = f'〔{name}｜{status_txt}〕'
    p_el.insert(ins, make_run(star_s, bold=True, color='C96A1B'))
    p_el.insert(ins + 1, make_run(f'{num}．', bold=True))
    p_el.insert(ins + 2, make_run(tag_s, bold=True, color=status_col))


def add_heading_p(doc, body, sect_pr, txt, sz_pt=13, color='164A84', before=140):
    p = doc.add_paragraph()
    body.remove(p._p)
    pPr = p._p.get_or_add_pPr()
    sp = OxmlElement('w:spacing'); sp.set(qn('w:before'), str(before)); sp.set(qn('w:after'), '60'); pPr.append(sp)
    p._p.append(make_run(txt, bold=True, color=color, size_pt=sz_pt))
    sect_pr.addprevious(p._p)


def build_bank(src_docx, out_docx, lessons_spec, title_text=None):
    src = Document(str(src_docx))
    src_els = list(src.element.body)
    doc = Document(str(src_docx))
    body = doc.element.body
    for el in list(body)[:-1]:
        body.remove(el)
    sect_pr = body.find(qn('w:sectPr'))

    head_title = title_text or '一轮复习例题习题全库整合与闭环删留台账'
    add_heading_p(doc, body, sect_pr, head_title, sz_pt=15, color='000000', before=0)
    add_heading_p(doc, body, sect_pr, '说明：★基础  ★★中档  ★★★拔尖；蓝标＝入选课堂核心变式，绿标＝★A组自研，紫标＝移入课后作业，灰/红标＝大课砍掉（保一模进度）', sz_pt=9.5, color='555555', before=20)

    q_total = 0
    for les in lessons_spec:
        add_heading_p(doc, body, sect_pr, les['label'], sz_pt=13, color='164A84', before=160)
        if les.get('pz'):
            add_heading_p(doc, body, sect_pr, '【原卷判断正误备查（课首挑 2 句口头排雷）】', sz_pt=10.5, color='8B4513', before=60)
            for a, b in les['pz']:
                for i in range(a, b + 1):
                    if not is_banner(src_els[i]):
                        sect_pr.addprevious(clone_el(src_els[i], src.part, doc.part))
        for cat in les['categories']:
            add_heading_p(doc, body, sect_pr, cat['head'], sz_pt=11.5, color='1F5FA8', before=110)
            q_no = 0
            for q in cat['questions']:
                q_no += 1
                q_total += 1
                a, b = q['range']
                first = True
                for i in range(a, b + 1):
                    if is_banner(src_els[i]):
                        continue
                    c = clone_el(src_els[i], src.part, doc.part)
                    if first and c.tag == qn('w:p'):
                        inject_prefix(c, q_no, q['stars'], q['name'], q['status'], q['color'])
                        first = False
                    sect_pr.addprevious(c)

    out_docx = Path(out_docx)
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    print('Saved bank:', out_docx, 'total:', q_total)
