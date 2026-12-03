# -*- coding: utf-8 -*-
"""把物理因素单被拆成两行的「测量地点 / 测量日期」合并回母版的单行 6 行结构。"""
import sys
from copy import deepcopy
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from reportform_spec import flat, row_cells, grid_of, is_fields

OK_GRID = {(1068, 4325, 1044, 2750), (1068, 718, 3607, 1044, 2750)}


def span_of(tc):
    pr = tc.find(qn('w:tcPr'))
    g = pr.find(qn('w:gridSpan')) if pr is not None else None
    return int(g.get(qn('w:val'))) if g is not None else 1


def set_span(tc, n):
    pr = tc.find(qn('w:tcPr'))
    if pr is None:
        pr = OxmlElement('w:tcPr')
        tc.insert(0, pr)
    g = pr.find(qn('w:gridSpan'))
    if n <= 1:
        if g is not None:
            pr.remove(g)
        return
    if g is None:
        g = OxmlElement('w:gridSpan')
        pr.append(g)
    g.set(qn('w:val'), str(n))


def set_tcw(tc, w):
    pr = tc.find(qn('w:tcPr'))
    if pr is None:
        pr = OxmlElement('w:tcPr')
        tc.insert(0, pr)
    tw = pr.find(qn('w:tcW'))
    if tw is None:
        tw = OxmlElement('w:tcW')
        pr.append(tw)
    tw.set(qn('w:w'), str(w))
    tw.set(qn('w:type'), 'dxa')


def main(path, dry=False):
    d = docx.Document(path)
    n = 0
    for tbl in d.element.body.iter(qn('w:tbl')):
        if tbl.getparent().tag != qn('w:body') or not is_fields(tbl):
            continue
        grid = tuple(grid_of(tbl))
        trs = tbl.findall(qn('w:tr'))
        if len(trs) != 7 or grid not in OK_GRID:
            continue
        r2, r3 = trs[2], trs[3]
        c2 = row_cells(r2)
        c3 = row_cells(r3)
        if len(c2) != 2 or flat(c2[0]) != '测量地点':
            continue
        if len(c3) < 2 or flat(c3[0]) != '测量日期':
            continue
        # r2 第二个格失去 2 列（让给 测量日期 + 日期）
        big = c2[1]
        sp = span_of(big)
        if sp < 3:
            print('  ! 跳过（span=%d 无法让出 2 列）' % sp)
            continue
        set_span(big, sp - 2)
        # 移入 测量日期 / 日期
        lab = deepcopy(c3[0])
        val = deepcopy(c3[1])
        set_span(lab, 1)
        set_span(val, 1)
        r2.append(lab)
        r2.append(val)
        tbl.remove(r3)
        # 重算这一行 tcW
        gi = 0
        for tc in row_cells(r2):
            s = span_of(tc)
            set_tcw(tc, sum(grid[gi:gi + s]))
            gi += s
        n += 1
        print('  合并：%s' % flat(c2[1])[:18])
    print('共合并 %d 张' % n)
    if not dry:
        d.save(path)
        print('已写入')


if __name__ == '__main__':
    main(sys.argv[1], '--dry' in sys.argv)
