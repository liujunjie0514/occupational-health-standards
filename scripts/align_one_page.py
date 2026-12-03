# -*- coding: utf-8 -*-
"""按母版规格就地校正一页式报告单（不重建、不动结构）。

母版基准（spec_master_reportform.json + 母版实测）：
  字段表     rows=8  grid=[1068, 667, 3658, 1044, 2750]  tblW=9187
  内嵌结果表        grid=[1043, 1760, 4264, 1130, 887]   tblW=9084
  子标题行 680 / 表头行 567 / 数据行 397（均 atLeast）

用法：
  python align_one_page.py <docx> [--dry]
"""
import sys
from copy import deepcopy
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from reportform_spec import flat, row_cells, grid_of, is_fields

FIELD_GRID = [1068, 667, 3658, 1044, 2750]
FIELD_W = 9187
# 母版内嵌表 1043/1760/4264/1130/887（总 9084）是母版 r7 内缩版；
# 本项目 r7 满宽 9187，内嵌表须同宽，否则「检测结果（mg/m3）」表头折 3 行。
INNER_GRID = [1054, 2115, 3903, 1129, 986]
INNER_W = 9187
# 母版 680/567/397；本项目多日分块把一页塞满，需整份统一降级时传 624,567,391
H_SUB, H_HDR, H_DATA = 680, 567, 397


def set_grid(tbl, cols, total):
    g = tbl.find(qn('w:tblGrid'))
    if g is not None:
        tbl.remove(g)
    g = OxmlElement('w:tblGrid')
    for w in cols:
        gc = OxmlElement('w:gridCol')
        gc.set(qn('w:w'), str(w))
        g.append(gc)
    # tblGrid 必须紧跟 tblPr
    pr = tbl.find(qn('w:tblPr'))
    pr.addnext(g)
    # 总宽
    tw = pr.find(qn('w:tblW'))
    if tw is None:
        tw = OxmlElement('w:tblW')
        pr.append(tw)
    tw.set(qn('w:w'), str(total))
    tw.set(qn('w:type'), 'dxa')


def fix_tcw(tbl, cols):
    """按 tblGrid 重算每个 tc 的 tcW（考虑 gridSpan 与后续网格）。"""
    for tr in tbl.findall(qn('w:tr')):
        gi = 0
        for tc in row_cells(tr):
            pr = tc.find(qn('w:tcPr'))
            if pr is None:
                pr = OxmlElement('w:tcPr')
                tc.insert(0, pr)
            span = 1
            gs = pr.find(qn('w:gridSpan'))
            if gs is not None:
                span = int(gs.get(qn('w:val')))
            w = sum(cols[gi:gi + span])
            gi += span
            if gi > len(cols):
                break
            tw = pr.find(qn('w:tcW'))
            if tw is None:
                tw = OxmlElement('w:tcW')
                pr.append(tw)
            tw.set(qn('w:w'), str(w))
            tw.set(qn('w:type'), 'dxa')


def set_h(tr, val):
    pr = tr.find(qn('w:trPr'))
    if pr is None:
        pr = OxmlElement('w:trPr')
        tr.insert(0, pr)
    h = pr.find(qn('w:trHeight'))
    if h is None:
        h = OxmlElement('w:trHeight')
        pr.append(h)
    old = (h.get(qn('w:val')), h.get(qn('w:hRule')))
    h.set(qn('w:val'), str(val))
    h.set(qn('w:hRule'), 'atLeast')
    return old


def main(path, rowh=None, dry=False):
    global H_SUB, H_HDR, H_DATA
    if rowh:
        H_SUB, H_HDR, H_DATA = rowh
    d = docx.Document(path)
    nfields = ninner = nrow = 0
    for tbl in d.element.body.iter(qn('w:tbl')):
        if tbl.getparent().tag != qn('w:body') or not is_fields(tbl):
            continue
        trs = tbl.findall(qn('w:tr'))
        # 只处理「化学因素一页式」：8 行 5 列且含空气收集器类型。
        # 物理因素单（噪声/高温/紫外/工频/照明/风速）是 4 列结构，
        # 恰好等于母版变体 1068/718/3607/1044/2750 与 1068/4325/1044/2750，不得改。
        if len(trs) != 8 or len(grid_of(tbl)) != 5 or '空气收集器类型' not in flat(tbl):
            continue
        # 字段表
        if grid_of(tbl) != FIELD_GRID:
            nfields += 1
            set_grid(tbl, FIELD_GRID, FIELD_W)
            fix_tcw(tbl, FIELD_GRID)
        # 内嵌结果表
        for nt in trs[-1].iter(qn('w:tbl')):
            if nt is trs[-1]:
                continue
            ninner += 1
            if grid_of(nt) != INNER_GRID:
                set_grid(nt, INNER_GRID, INNER_W)
                fix_tcw(nt, INNER_GRID)
            for t in nt.findall(qn('w:tr')):
                cs = row_cells(t)
                if not cs:
                    continue
                t0 = flat(cs[0])
                if len(cs) == 1 and '检测结果' in t0:
                    set_h(t, H_SUB); nrow += 1
                elif '样品编号' in t0:
                    set_h(t, H_HDR); nrow += 1
                elif len(cs) >= 5:
                    set_h(t, H_DATA); nrow += 1
    print('字段表校正 %d 张 / 内嵌表 %d 张 / 行高 %d 行' % (nfields, ninner, nrow))
    if dry:
        print('[dry] 未写入')
        return
    d.save(path)
    print('已写入', path)


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    rh = None
    for a in args[1:]:
        if ',' in a:
            rh = tuple(int(x) for x in a.split(','))
    main(args[0], rh, '--dry' in sys.argv)
