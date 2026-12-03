# -*- coding: utf-8 -*-
"""把「字段表末行内嵌结果表」拆成独立结果页（两页式）。

适用：单 23/25/32/38 —— 内嵌结果表太高，整行被挤到下一页，
导致结果页顶部只剩「检测结果 / 测量结果」标签、没有单号标题。

做法：
  1. r7 单元格内的内嵌结果表 + 说明段 + 「（以下空白）」整体移到字段表之后；
  2. 结果表之前插入单号段落（复制本单标题段落），并分页；
  3. r7 只留标签 + 「见报告单第__页。」，行高回落到 680。

用法：python fix_inline_result.py <docx> 23 25 32 38
"""
import copy
import os
import re
import sys

import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from reportform_spec import flat, row_cells, row_h, is_fields  # noqa


def norm(s):
    return re.sub(r'\s+', '', s or '')


def find_unit(d, no):
    """返回 (单号段落, 字段表, r7)；单号段落可为 None。"""
    els = list(d.element.body.iterchildren())
    for i, el in enumerate(els):
        if el.tag != qn('w:tbl') or not is_fields(el):
            continue
        trs = el.findall(qn('w:tr'))
        if len(trs) < 5 or len(trs) > 10:
            continue
        prev = els[i - 1] if i > 0 else None
        if prev is None or prev.tag != qn('w:p'):
            continue
        m = re.search(r'报告单[（(](\d{1,2})[)）]', norm(flat(prev)))
        if not m or int(m.group(1)) != no:
            continue
        return prev, el, trs[-1]
    return None, None, None


def set_height(tr, val=680):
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


def main(path, numbers, dry=False):
    d = docx.Document(path)
    for no in numbers:
        p_no, tbl, r7 = find_unit(d, no)
        if tbl is None:
            print('单%-3d 未找到字段表' % no)
            continue
        cells = row_cells(r7)
        tc = cells[0]
        kids = list(tc.iterchildren())
        inner = [k for k in kids if k.tag == qn('w:tbl')]
        if not inner:
            print('单%-3d r7 无内嵌表，跳过' % no)
            continue
        inner_tbl = inner[0]
        after = []
        seen = False
        for k in kids:
            if k is inner_tbl:
                seen = True
                continue
            if seen and k.tag == qn('w:p'):
                after.append(k)
        print('单%-3d r7 高=%s 内嵌表 %d 行，带出段 %d 个' % (
            no, row_h(r7), len(inner_tbl.findall(qn('w:tr'))), len(after)))
        if dry:
            continue

        # 单号段落：复制字段表前的标题段落
        if p_no is not None:
            new_p = copy.deepcopy(p_no)
            for p in new_p.iter(qn('w:p')):
                Paragraph(p, None).paragraph_format.page_break_before = True
            for p in new_p.iter(qn('w:p')):
                pPr = p.find(qn('w:pPr'))
                if pPr is not None:
                    el = pPr.find(qn('w:tbllHeader'))
        else:
            new_p = None

        # 取出内嵌表与后续段落
        tc.remove(inner_tbl)
        for e in after:
            tc.remove(e)

        # 依序插入到字段表之后
        anchor = tbl
        if new_p is not None:
            anchor.addnext(new_p)
            anchor = new_p
        anchor.addnext(inner_tbl)
        anchor = inner_tbl
        for e in after:
            anchor.addnext(e)
            anchor = e

        # r7 只留标签 + 见页句
        ps = [k for k in tc.iterchildren() if k.tag == qn('w:p')]
        if not ps:
            p = OxmlElement('w:p')
            tc.append(p)
            ps = [p]
        p_lbl = ps[0]
        # 若已有「见报告单第」段则复用，否则新建
        has_see = any('见报告单第' in flat(k) for k in ps)
        if not has_see:
            np = copy.deepcopy(ps[-1] if len(ps) > 1 else p_lbl)
            for t in np.iter(qn('w:t')):
                t.text = ''
            ts = [t for t in np.iter(qn('w:t'))]
            if not ts:
                r = OxmlElement('w:r')
                t = OxmlElement('w:t')
                t.text = '见报告单第__页。'
                r.append(t)
                np.append(r)
            else:
                ts[0].text = '见报告单第__页。'
            tc.append(np)
        # 其余多余段落（原说明/以下空白如已被带走则不会在此）
        set_height(r7, 680)
        print('单%-3d 已拆分' % no)

    if not dry:
        d.save(path)
        print('已保存')


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('-')]
    main(args[0], [int(x) for x in args[1:]], '--dry' in sys.argv)
