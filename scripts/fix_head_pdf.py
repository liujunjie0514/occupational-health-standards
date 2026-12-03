# -*- coding: utf-8 -*-
"""纯 PDF 驱动：找出缺表头的页，在页首行前补「单号 + 部门标题（续）+ 列名」。

判定：页面顶部（y<200）找不到「检测结果报告单（N）」即为缺表头。
页首行类型：
  9 位编号 → 数据行，补 no + dept(续) + col
  部门标题（含「检测结果（」）→ 补 no
  列名（样品编号/测量序号）→ 补 no + dept(续)
  （以下空白）→ 直接删该行

用法：python fix_head_pdf.py <docx> <pdf> [--dry]
"""
import copy
import os
import re
import sys

import docx
import pymupdf as fitz
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

_here = os.path.dirname(os.path.abspath(__file__))
if _here not in sys.path:
    sys.path.insert(0, _here)
from reportform_spec import flat  # noqa

HDR = 'BHLWS-XP-2026-43'
FRONT = 3          # 前置页数（封面/说明/目录）


def norm(s):
    return re.sub(r'\s+', '', s or '')


def page_lines(pg):
    out = []
    for blk in pg.get_text('dict')['blocks']:
        if blk.get('type') != 0:
            continue
        for ln in blk['lines']:
            txt = ''.join(sp['text'] for sp in ln['spans'])
            if txt.strip():
                out.append((round(ln['bbox'][1], 1), round(ln['bbox'][0], 1), txt))
    return out


def scan(pdf):
    """返回 [(页码, 页首行文本, 类型)]。"""
    bad = []
    d = fitz.open(pdf)
    for i, pg in enumerate(d):
        if i < FRONT:
            continue
        lines = [l for l in page_lines(pg) if l[0] > 40 and HDR not in norm(l[2])[:200]]
        lines.sort(key=lambda l: (l[0], l[1]))
        if not lines:
            continue
        if any(re.search(r'报告单[（(]\d{1,2}[)）]', norm(l[2])) and l[0] < 200 for l in lines):
            continue
        y0 = lines[0][0]
        head = sorted((l for l in lines if abs(l[0] - y0) < 4), key=lambda l: l[1])
        text = norm(head[0][2])          # 最左侧片段＝该行第一列
        joined = norm(' '.join(l[2] for l in head))
        if re.match(r'^\d{8,9}', text):
            t = 'data'
        elif re.search(r'\d{8,9}', joined):
            t = 'data'
            text = joined
        elif ('样品编号' in joined or '采样时段' in joined or '测量序号' in joined
              or '测量区域' in joined):
            t = 'col'
        elif ('检测结果' in text or '测量结果' in text) and len(text) >= 12:
            t = 'dept'
        elif text.startswith('样品编号') or text.startswith('测量序号') or text.startswith('测量区域'):
            t = 'col'
        elif text.startswith('（以下空白）') or text.startswith('(以下空白)'):
            t = 'end'
        elif ('样品编号' in joined or '采样时段' in joined or '测量序号' in joined
              or '测量区域' in joined or '检测结果（' in joined):
            t = 'col'
        else:
            t = 'other'
        sid = ''
        for l in lines:
            mm = re.search(r'\d{8,9}', l[2])
            if mm:
                sid = mm.group(0)
                break
        bad.append((i + 1, text, t, sid))
    return bad


def all_rows(doc):
    """按文档顺序列出所有大表的行。"""
    out = []
    for tbl in doc.element.body.findall(qn('w:tbl')):
        trs = tbl.findall(qn('w:tr'))
        if len(trs) <= 10:
            continue
        for tr in trs:
            out.append(tr)
    return out


def find_tr(rows, text, kind, sid=''):
    """按页首文本定位对应的 tr；有编号时先定位编号行，再向前取同类型行。"""
    if sid:
        base = None
        for j, tr in enumerate(rows):
            if norm(flat(tr)).startswith(sid):
                base = j
                break
        if base is not None:
            for j in range(base, -1, -1):
                if kind_of_tr(rows[j]) == kind:
                    return rows[j]
            return rows[base]
    if kind == 'data':
        m = re.search(r'\d{8,9}', text)
        if m:
            sid = m.group(0)
            for tr in rows:
                if norm(flat(tr)).startswith(sid):
                    return tr
            for tr in rows:
                if sid in norm(flat(tr)):
                    return tr
        return None
    key = text.replace('（续）', '')
    for tr in rows:
        if norm(flat(tr)).replace('（续）', '') == key:
            return tr
    # 退回：前 12 字 + 日期同时命中（同部门多日期块的唯一区分手段）
    m = re.search(r'[（(]\d{1,2}月\d{1,2}日[)）]', key)
    if m:
        date = m.group(0)
        for tr in rows:
            t = norm(flat(tr))
            if t.startswith(key[:12]) and date in t:
                return tr
    return None


def set_pagebreak(tr, on=True):
    for p in tr.iter(qn('w:p')):
        para = Paragraph(p, None)
        if para.paragraph_format.page_break_before != on:
            para.paragraph_format.page_break_before = on


def clean_tr(tr):
    trPr = tr.find(qn('w:trPr'))
    if trPr is not None:
        for tag in ('w:tblHeader', 'w:cantSplit'):
            el = trPr.find(qn(tag))
            if el is not None:
                trPr.remove(el)
    set_pagebreak(tr, False)


def add_suffix(tr):
    ts = [t for t in tr.iter(qn('w:t')) if (t.text or '').strip()]
    if ts and '（续）' not in flat(tr):
        ts[-1].text = (ts[-1].text or '') + '（续）'


def kind_of_tr(tr):
    s = norm(flat(tr))
    if re.match(r'^检测结果报告单[（(]\d', s):
        return 'no'
    if s.startswith('样品编号') or s.startswith('测量序号') or s.startswith('测量区域'):
        return 'col'
    if s.startswith('（以下空白）') or s.startswith('(以下空白)'):
        return 'end'
    if '检测结果（' in s or '测量结果（' in s:
        return 'dept'
    if re.match(r'^\d{8,9}', s):
        return 'data'
    return 'other'


def main(docx_path, pdf_path, dry=False):
    bad = scan(pdf_path)
    print('缺表头页 %d：' % len(bad))
    for p in bad:
        print('   p%-3d %-8s %s' % (p[0], p[2], p[1][:46]))
    if not bad:
        return 0

    doc = docx.Document(docx_path)
    rows = all_rows(doc)
    acts = []
    for pno, text, kind, sid in bad:
        tr = find_tr(rows, text, kind, sid)
        if tr is None:
            print('   !! p%-3d 定位失败：%s' % (pno, text[:30]))
            continue
        acts.append((tr, kind, text, pno))

    if dry:
        return len(acts)

    for tr, kind, text, pno in reversed(acts):
        if kind == 'other':
            print('   p%-3d 跳过未识别页首：%s' % (pno, text[:26]))
            continue
        if kind == 'end':
            tr.getparent().remove(tr)
            print('   p%-3d 删除孤立「（以下空白）」' % pno)
            continue
        # 找本单的 no / dept / col 源行
        idx = rows.index(tr)
        no_src = dept_src = col_src = None
        for j in range(idx - 1, -1, -1):
            k = kind_of_tr(rows[j])
            if k == 'no':
                no_src = rows[j]
                break
            if k == 'dept' and dept_src is None:
                dept_src = rows[j]
            elif k == 'col' and col_src is None:
                col_src = rows[j]
        if no_src is None:
            print('   !! p%-3d 找不到单号行' % pno)
            continue
        prev = tr.getprevious()
        if prev is not None and prev.tag == qn('w:tr') and kind_of_tr(prev) == 'no':
            print('   p%-3d 已有单号行，跳过' % pno)
            continue
        ins = [copy.deepcopy(no_src)]
        if kind in ('col', 'data'):
            if dept_src is not None:
                nd = copy.deepcopy(dept_src)
                add_suffix(nd)
                ins.append(nd)
        if kind == 'data' and col_src is not None:
            ins.append(copy.deepcopy(col_src))
        for el in ins:
            clean_tr(el)
            tr.addprevious(el)
        set_pagebreak(ins[0], True)
        print('   p%-3d 插入 %d 行（%s）' % (pno, len(ins), kind))

    doc.save(docx_path)
    print('已保存')
    return len(acts)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    main(args[0], args[1], '--dry' in sys.argv)
