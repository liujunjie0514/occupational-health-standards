# -*- coding: utf-8 -*-
"""按页容量重排多页式大表：每页页首都带表头，续页标题加（续）。

模型（twips，实测）：
  页容量 14456 = 页高 16838 − 上下边距各 1191
  单号行 1146 / 部门标题 1070 / 列名 576 / 数据行 401
断页规则：
  - 单首行（单号行）强制新页；
  - 普通行超容量则断页，新页按缺失补表头；
  - 遇到部门标题行时预判「标题+列名+1 行数据」放不下就提前断页，
    把标题整体带到新页，避免标题孤零零留在页底。

用法：python reflow_pages.py <docx> [--dry] [--cap=14456]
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
from reportform_spec import flat, is_fields, row_h  # noqa

CAP = 14456
H = {'no': 1146, 'dept': 1070, 'col': 576, 'data': 401, 'end': 401, 'other': 401}


def norm(s):
    return re.sub(r'\s+', '', s or '')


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


def height_of(tr, kind):
    """按实测渲染高度取上限：声明值常小于实际（atLeast）。"""
    h = row_h(tr)
    try:
        v = int(h)
    except (TypeError, ValueError):
        v = 0
    floor = H.get(kind, H['data'])
    if kind == 'dept':
        floor = 1170          # 标题折行时更高
    return max(v or 0, floor)


def set_pagebreak(tr, on=True):
    for p in tr.iter(qn('w:p')):
        para = Paragraph(p, None)
        if para.paragraph_format.page_break_before != on:
            para.paragraph_format.page_break_before = on


def add_suffix(tr):
    ts = [t for t in tr.iter(qn('w:t')) if (t.text or '').strip()]
    if ts and '（续）' not in flat(tr):
        ts[-1].text = (ts[-1].text or '') + '（续）'


def clean_tr(tr):
    trPr = tr.find(qn('w:trPr'))
    if trPr is not None:
        for tag in ('w:tblHeader', 'w:cantSplit'):
            el = trPr.find(qn(tag))
            if el is not None:
                trPr.remove(el)
    set_pagebreak(tr, False)


def main(path, dry=False, cap=CAP):
    d = docx.Document(path)
    plan = []
    for tbl in d.element.body.findall(qn('w:tbl')):
        if not is_fields(tbl) or len(tbl.findall(qn('w:tr'))) <= 10:
            continue
        trs = tbl.findall(qn('w:tr'))
        kinds = [kind_of(flat(t)) for t in trs]
        starts = [i for i, k in enumerate(kinds) if k == 'no']
        if not starts:
            continue
        # 从第一个单号行起，逐单模拟
        for si, st in enumerate(starts):
            end = starts[si + 1] if si + 1 < len(starts) else len(trs)
            seq = trs[st:end]
            ks = kinds[st:end]
            # 本单最后一行的「以下空白」不参与断页预判
            used = 0
            for idx, (tr, k) in enumerate(zip(seq, ks)):
                h = height_of(tr, k)
                if idx == 0:
                    if not dry:
                        set_pagebreak(tr, True)
                    used = h
                    continue
                if k == 'dept':
                    need = h + H['col'] + H['data']
                    if used + need > cap:
                        plan.append((path, tr, 'no', k))
                        used = H['no'] + h
                        continue
                    used += h
                    continue
                if used + h > cap:
                    plan.append((path, tr, 'multi' if k in ('data', 'col') else 'no', k))
                    used = (H['no'] + H['dept'] + H['col'] if k in ('data',) else
                            H['no'] + H['dept'] if k == 'col' else H['no']) + h
                    continue
                used += h

    print('计划断页 %d 处' % len(plan))
    from collections import Counter
    print(Counter(p[2] for p in plan))
    if dry:
        return

    # 执行：按断页点插入表头并加 pageBreakBefore
    # 需要每处知道其所属单的 no/dept/col 源行
    for tbl in d.element.body.findall(qn('w:tbl')):
        if not is_fields(tbl) or len(tbl.findall(qn('w:tr'))) <= 10:
            continue
        trs = tbl.findall(qn('w:tr'))
        kinds = [kind_of(flat(t)) for t in trs]
        starts = [i for i, k in enumerate(kinds) if k == 'no']
        for si, st in enumerate(starts):
            end = starts[si + 1] if si + 1 < len(starts) else len(trs)
            no_tr = trs[st]
            no_done = False
            cur_dept = None
            cur_col = None
            used = 0
            i = st
            while i < end:
                tr = trs[i]
                k = kinds[i]
                h = height_of(tr, k)
                if i == st:
                    used = h
                    i += 1
                    continue
                if k == 'dept':
                    cur_dept = tr
                    if used + h + H['col'] + H['data'] > cap:
                        nn = copy.deepcopy(no_tr)
                        clean_tr(nn)
                        tr.addprevious(nn)
                        set_pagebreak(nn, True)
                        used = H['no'] + h
                        i += 1
                        continue
                    used += h
                    i += 1
                    continue
                if k == 'col':
                    cur_col = tr
                if used + h > cap and not (k == 'end' and used + h <= 14456):
                    ins = [copy.deepcopy(no_tr)]
                    if k == 'data' and cur_dept is not None:
                        nd = copy.deepcopy(cur_dept)
                        add_suffix(nd)
                        ins.append(nd)
                    elif k == 'col' and cur_dept is not None:
                        nd = copy.deepcopy(cur_dept)
                        add_suffix(nd)
                        ins.append(nd)
                    if k == 'data' and cur_col is not None:
                        ins.append(copy.deepcopy(cur_col))
                    for el in ins:
                        clean_tr(el)
                        tr.addprevious(el)
                    set_pagebreak(ins[0], True)
                    used = (H['no'] + (H['dept'] if len(ins) > 1 else 0) +
                            (H['col'] if len(ins) > 2 else 0)) + h
                    i += 1
                    continue
                used += h
                i += 1

    d.save(path)
    print('已保存')


if __name__ == '__main__':
    args = sys.argv[1:]
    cap = CAP
    for a in args:
        if a.startswith('--cap='):
            cap = int(a.split('=')[1])
    main(args[0], '--dry' in args, cap)
