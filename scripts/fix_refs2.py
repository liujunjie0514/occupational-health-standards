# -*- coding: utf-8 -*-
"""按当前 PDF 的印刷页码重算全部「见报告单第X页」。

规则：
  - 每张单的页列表（页首单号所在页）第一页是字段表页，其后为结果页；
  - 见页句取结果页范围 pages[1] ~ pages[-1]；
  - 单页式（只有一页）不含见页句。
用法：python fix_refs2.py <docx>
"""
import os
import re
import sys
from collections import defaultdict

import docx
import pymupdf as fitz
from docx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from reportform_spec import flat  # noqa


def norm(s):
    return re.sub(r'\s+', '', s or '')


def pages_by_unit(pdf_path):
    d = fitz.open(pdf_path)
    rng = defaultdict(list)
    for pg in d:
        txt = norm(pg.get_text('text'))
        m = re.search(r'第(\d{1,3})页/共(\d{1,3})(?!\d)', txt)
        pr = int(m.group(1)) if m else None
        lines = []
        for blk in pg.get_text('dict')['blocks']:
            if blk.get('type') != 0:
                continue
            for ln in blk['lines']:
                t = ''.join(sp['text'] for sp in ln['spans'])
                if t.strip() and 'BHLWS-XP-2026-43' not in norm(t):
                    lines.append((ln['bbox'][1], t))
        lines.sort()
        if not lines:
            continue
        m2 = re.search(r'报告单[（(](\d{1,2})[)）]', norm(lines[0][1]))
        if m2 and pr:
            rng[int(m2.group(1))].append(pr)
    return rng, d.page_count


def main(path):
    rng, npages = pages_by_unit(path[:-5] + '.pdf')
    d = docx.Document(path)
    cur = None
    n = 0
    for p in d.element.body.iter(qn('w:p')):
        t = flat(p)
        m = re.search(r'报告单[（(](\d{1,2})[)）]', t)
        if m:
            cur = int(m.group(1))
            continue
        if '见报告单第' not in t or cur is None:
            continue
        ps = rng.get(cur)
        if not ps or len(ps) < 2:
            print('单%-3d 页信息不足 %s，跳过' % (cur, ps))
            continue
        res = ps[1:]
        a, b = min(res), max(res)
        new = '见报告单第%d页。' % a if a == b else '见报告单第%d-%d页。' % (a, b)
        if '检测结果' in t and '检测结果见' not in new:
            new = '检测结果' + new
        ts = [x for x in p.iter(qn('w:t'))]
        if not ts:
            continue
        ts[0].text = new
        for x in ts[1:]:
            x.text = ''
        n += 1
        print('单%-3d %-26s -> %s' % (cur, t[:26], new))
    d.save(path)
    print('更新 %d 处，PDF 共 %d 页' % (n, npages))


if __name__ == '__main__':
    main(sys.argv[1])
