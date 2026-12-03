# -*- coding: utf-8 -*-
"""
部门标题行「日期不加粗」校正。

需求（2026-12-03 用户）：报告单表头里的日期一律不加粗，
即「XX工作场所空气中YYY浓度检测结果（9月9日）」中的（9月9日）用常规字重，
标题主体保持加粗；「（续）」仍随标题加粗。

做法：把标题段落的 run 按日期片段拆开，日期 run 显式写 <w:b w:val="0"/>，
其余 run 保持原 bold。不新建段落样式、不改字号、不动行距。

用法：python unbold_date.py [docx路径] [--dry]
"""
import os
import re
import sys
from copy import deepcopy

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run

DATE_RE = re.compile(r'（\d{1,2}月\d{1,2}日）')
TITLE_HINT = ('检测结果', '测量结果')


def iter_title_paras(doc):
    """遍历所有表格单元格中形如部门标题的段落（按 tc 元素去重）。"""
    seen = set()
    for tbl in doc.tables:
        for tr in tbl.rows:
            for tc in tr._tr.findall(qn('w:tc')):
                if tc in seen:
                    continue
                seen.add(tc)
                for p in tc.findall(qn('w:p')):
                    yield p


def para_text(p):
    return ''.join(t.text or '' for t in p.iter(qn('w:t')))


def split_run_dates(run):
    """把 run 内日期片段拆成独立 run 并设不加粗，返回改动处数。"""
    text = run.text
    if not text or not DATE_RE.search(text):
        return 0
    if run.bold is False:          # 已经不加粗
        return 0

    segs, pos = [], 0
    for m in DATE_RE.finditer(text):
        if m.start() > pos:
            segs.append((text[pos:m.start()], True))
        segs.append((m.group(0), False))
        pos = m.end()
    if pos < len(text):
        segs.append((text[pos:], True))
    if all(is_b for _, is_b in segs):
        return 0

    old = run._r
    parent_run = run._parent
    keep_bold = run.bold
    news = []
    for seg_text, is_bold in segs:
        nr = deepcopy(old)
        for ch in list(nr):
            if ch.tag != qn('w:rPr'):
                nr.remove(ch)
        t = OxmlElement('w:t')
        t.text = seg_text
        t.set(qn('xml:space'), 'preserve')
        nr.append(t)
        rr = Run(nr, parent_run)
        if is_bold:
            if keep_bold is True:
                rr.bold = True
        else:
            rr.bold = False
        news.append(nr)

    for nr in news:
        old.addprevious(nr)
    old.getparent().remove(old)
    return sum(1 for _, is_b in segs if not is_b)


def main():
    dry = '--dry' in sys.argv
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if not args:
        print("用法: python unbold_date.py <报告单.docx> [--dry]")
        return 1
    path = args[0]

    doc = Document(path)
    hit_para, hit_run = 0, 0
    samples = []
    for p in iter_title_paras(doc):
        txt = para_text(p)
        if len(txt) < 12 or not any(h in txt for h in TITLE_HINT):
            continue
        if not DATE_RE.search(txt):
            continue
        p_el = p
        # 该段落里的 run
        runs = [Run(r, None) for r in p_el.findall(qn('w:r'))]
        changed = 0
        for r in runs:
            if r._r.getparent() is None:
                continue
            changed += split_run_dates(r)
        if changed:
            hit_para += 1
            hit_run += changed
            if len(samples) < 6:
                samples.append(txt[:60])

    print("命中标题段落: %d 个，拆分日期片段: %d 处" % (hit_para, hit_run))
    for s in samples:
        print("  例:", s)
    if dry:
        print("(--dry 不保存)")
        return
    doc.save(path)
    print("已保存:", path)


if __name__ == '__main__':
    main()
