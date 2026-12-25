#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
列出备课组既有复习讲义 / 校本旧学案 / 本讲备选习题库（.docx）的正文段落：下标、图片尺寸、文字（EQ 域代码以 {…} 显示，可读出分式/根号）
用法：python3 scripts/dump_doc.py 备选习题库.docx --full
"""
import sys
from docx import Document
from docx.oxml.ns import qn

d = Document(sys.argv[1])
full = "--full" in sys.argv
for i, el in enumerate(d.element.body):
    s = ""
    for x in el.iter():
        if x.tag == qn("w:t"):
            s += x.text or ""
        elif x.tag == qn("w:instrText") and "INCLUDEPICTURE" not in (x.text or ""):
            s += "{" + (x.text or "").strip() + "}"
    imgs = []
    for x in el.iter():
        if x.tag.endswith("}shape") and x.get("style"):
            st = dict(kv.split(":") for kv in x.get("style").split(";") if ":" in kv)
            imgs.append(f"{st.get('width','?')}x{st.get('height','?')}")
        elif x.tag.endswith("}extent"):
            imgs.append(f"{int(x.get('cx'))/12700:.0f}ptx{int(x.get('cy'))/12700:.0f}pt")
    tag = el.tag.split("}")[1]
    img = f" [图 {' '.join(imgs)}]" if imgs else ""
    print(f"{i} {tag}{img} {s if full else s[:160]}")
