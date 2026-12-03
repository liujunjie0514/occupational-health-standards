# -*- coding: utf-8 -*-
"""轻微压缩多页式大表的行距与续页表头，让「差几行就跨页」的单合回一页。

只动多页式大表（is_fields 且行数 > 10），不碰一页式单的字段表与内嵌结果表。

压缩口径（保守，观感上仍是正常行距）：
  数据行   段落行距 360 auto(1.5 倍) → 300 auto(1.25 倍)
  列名行   exact 240 → 230，行高 567 → 500
  部门标题 exact 320 → 280，字号 14pt → 13pt，行高 624 → 560
  单号行   字号 22pt → 20pt，行间距 exact 480，行高 340 → 320

用法：python compact_rows.py <docx> [--dry]
"""
import os
import re
import sys

import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt

_here = os.path.dirname(os.path.abspath(__file__))
if _here not in sys.path:
    sys.path.insert(0, _here)
from reportform_spec import flat, is_fields  # noqa

DATA_LINE_EXACT = 220   # 12pt → 11pt（10.5pt 字留 0.5pt 余量，不裁字）
DATA_LINE_AUTO = 285    # 1.5 → 1.19 倍
DATA_TRH = 290
COL_LINE, COL_TRH = 220, 440
DEPT_LINE, DEPT_SZ, DEPT_TRH = 300, 28, 620     # 标题保 14pt，只压行距
NO_LINE, NO_SZ, NO_TRH = 440, 40, 320


def norm(s):
    return re.sub(r'\s+', '', s or '')


def get_line(tr):
    """取行内首个有 spacing 的段落值，返回 (line, rule)。"""
    for p in tr.iter(qn('w:p')):
        pPr = p.find(qn('w:pPr'))
        if pPr is None:
            continue
        sp = pPr.find(qn('w:spacing'))
        if sp is not None and sp.get(qn('w:line')):
            return int(sp.get(qn('w:line'))), sp.get(qn('w:lineRule')) or 'auto'
    return None, None


def get_trh(tr):
    trPr = tr.find(qn('w:trPr'))
    if trPr is None:
        return None
    h = trPr.find(qn('w:trHeight'))
    if h is None:
        return None
    try:
        return int(h.get(qn('w:val')))
    except (TypeError, ValueError):
        return None


def shrink_trh(tr, target):
    """行高只降不升：原本更矮的保持不动。"""
    cur = get_trh(tr)
    if cur is not None and cur <= target:
        return
    set_trh(tr, target)


def kind_of(s):
    s = norm(s)
    if re.match(r'^检测结果报告单[（(]\d', s):
        return 'no'
    if s.startswith('样品编号') or s.startswith('测量序号'):
        return 'col'
    if s.startswith('（以下空白）') or s.startswith('(以下空白)'):
        return 'end'
    if '检测结果（' in s or '测量结果（' in s:
        return 'dept'
    if re.match(r'^\d{8,9}', s):
        return 'data'
    return 'other'


def set_line(tr, line, rule='exact'):
    """给行内所有段落设定行距（用 python-docx 保证元素顺序合法）。"""
    from docx.text.paragraph import Paragraph
    for p in tr.iter(qn('w:p')):
        para = Paragraph(p, None)
        if rule == 'exact':
            para.paragraph_format.line_spacing = Pt(line / 20.0)
        else:
            para.paragraph_format.line_spacing = line / 240.0


def set_trh(tr, val):
    trPr = tr.find(qn('w:trPr'))
    if trPr is None:
        trPr = OxmlElement('w:trPr')
        tr.insert(0, trPr)
    h = trPr.find(qn('w:trHeight'))
    if h is None:
        h = OxmlElement('w:trHeight')
        trPr.append(h)
    h.set(qn('w:val'), str(val))
    h.set(qn('w:hRule'), 'atLeast')


def set_sz(tr, half_points):
    for r in tr.iter(qn('w:r')):
        rPr = r.find(qn('w:rPr'))
        if rPr is None:
            rPr = OxmlElement('w:rPr')
            r.insert(0, rPr)
        for tag in ('w:sz', 'w:szCs'):
            e = rPr.find(qn(tag))
            if e is not None:
                e.set(qn('w:val'), str(half_points))


def main(path, dry=False):
    d = docx.Document(path)
    stat = {'data': 0, 'no': 0, 'dept': 0, 'col': 0}
    for tbl in d.element.body.findall(qn('w:tbl')):
        trs = tbl.findall(qn('w:tr'))
        if not is_fields(tbl) or len(trs) <= 10:
            continue
        for tr in trs:
            k = kind_of(flat(tr))
            if k in ('data', 'end'):
                if dry:
                    stat['data'] += 1
                    continue
                line, rule = get_line(tr)
                if rule == 'auto':
                    if line and line > DATA_LINE_AUTO:
                        set_line(tr, DATA_LINE_AUTO, 'auto')
                elif line and line > DATA_LINE_EXACT:
                    set_line(tr, DATA_LINE_EXACT)
                shrink_trh(tr, DATA_TRH)
                stat['data'] += 1
            elif k == 'no':
                if dry:
                    stat['no'] += 1
                    continue
                set_sz(tr, NO_SZ)
                line, rule = get_line(tr)
                if not line or line > NO_LINE:
                    set_line(tr, NO_LINE)
                shrink_trh(tr, NO_TRH)
                stat['no'] += 1
            elif k == 'dept':
                if dry:
                    stat['dept'] += 1
                    continue
                set_sz(tr, DEPT_SZ)
                line, rule = get_line(tr)
                if line and line > DEPT_LINE:
                    set_line(tr, DEPT_LINE)
                shrink_trh(tr, DEPT_TRH)
                stat['dept'] += 1
            elif k == 'col':
                if dry:
                    stat['col'] += 1
                    continue
                line, rule = get_line(tr)
                if line and line > COL_LINE:
                    set_line(tr, COL_LINE)
                shrink_trh(tr, COL_TRH)
                stat['col'] += 1
    print('压缩统计：', stat)
    if dry:
        return
    d.save(path)
    print('已保存', path)


if __name__ == '__main__':
    main(sys.argv[1], '--dry' in sys.argv)
