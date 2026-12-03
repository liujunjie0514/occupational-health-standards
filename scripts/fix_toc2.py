# -*- coding: utf-8 -*-
"""重排后同步目录页码：按「检测项目」名匹配，页码取该单字段表页的印刷页码。"""
import os
import re
import sys
from collections import defaultdict

import docx
import pymupdf as fitz
from docx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from reportform_spec import flat, is_fields  # noqa


def norm(s):
    return re.sub(r'\s+', '', s or '')


def unit_pages(pdf_path):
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
    return {k: min(v) for k, v in rng.items()}


def unit_items(d):
    els = list(d.element.body.iterchildren())
    out = {}
    for i, el in enumerate(els):
        if el.tag != qn('w:tbl') or not is_fields(el):
            continue
        trs = el.findall(qn('w:tr'))
        prev = els[i - 1] if i > 0 else None
        if prev is None or prev.tag != qn('w:p'):
            continue
        m = re.search(r'报告单[（(](\d{1,2})[)）]', norm(flat(prev)))
        if not m:
            continue
        txt = norm(flat(trs[1])) if len(trs) > 1 else ''
        m2 = re.search(r'(?:检测项目|测量项目)(.+)$', txt)
        if m2:
            out[int(m.group(1))] = m2.group(1)
    return out


def main(path, dry=False):
    rng = unit_pages(path[:-5] + '.pdf')
    d = docx.Document(path)
    items = unit_items(d)
    print('单数', len(items), '有页号', len(rng))

    hit = miss = 0
    for p in d.element.body.iter(qn('w:p')):
        runs = p.findall(qn('w:r'))
        if len(runs) < 2:
            continue
        ts = [r for r in runs if r.find(qn('w:t')) is not None]
        if not ts:
            continue
        last = ts[-1]
        ptxt = ''.join(x.text or '' for x in last.iter(qn('w:t'))).strip()
        if not ptxt.isdigit():
            continue
        name = norm(''.join(x.text or '' for x in ts[0].iter(qn('w:t'))))
        if not name or len(name) > 30 or '/' in name:
            continue
        no = None
        for k, v in items.items():
            if v == name:
                no = k
                break
        if no is None:
            cands = [(k, v) for k, v in items.items()
                     if v.startswith(name) or name.startswith(v)]
            if cands:
                no = min(cands, key=lambda kv: abs(len(kv[1]) - len(name)))[0]
        if no is None or no not in rng:
            miss += 1
            print('  未匹配: %s -> %s' % (name, ptxt))
            continue
        new = str(rng[no])
        if new != ptxt and not dry:
            els = [x for x in last.iter(qn('w:t'))]
            els[0].text = new
            for x in els[1:]:
                x.text = ''
        hit += 1
        if new != ptxt:
            print('  %-22s %s -> %s（单%d）' % (name, ptxt, new, no))
    print('目录条目处理 %d，未匹配 %d' % (hit, miss))
    if not dry:
        d.save(path)
        print('已保存')


if __name__ == '__main__':
    main(sys.argv[1], '--dry' in sys.argv)
