# -*- coding: utf-8 -*-
"""检测报告格式定稿校正工具（技能内置，与项目无关，可直接 import）。

配套规范：references/report-format-lessons.md
依赖：python-docx、lxml（技能原有环境已具备）。

典型用法::

    import docx
    from report_format_fix import (
        fix_three_line_borders, center_table, merge_post_column,
        fix_merge_continuation_borders, strip_blank_rows, audit)

    d = docx.Document(out_docx)
    for tbl in d.tables:                       # 正文三线表
        fix_three_line_borders(tbl._element, title_rows=[0], header_rows=[1], last_rows=[7])
    for nest in report_form_result_tables(d):  # 报告单内嵌结果表
        strip_blank_rows(nest)
        merge_post_column(nest, col=1, header_rows=2)
        center_table(nest)
        fix_three_line_borders(nest, title_rows=[], header_rows=[1], last_rows=[len(rows)-1])
        fix_merge_continuation_borders(nest, header_rows=2)

命令行自检::

    python report_format_fix.py --check <报告.docx>

与 scripts/docx_table_utils.py 的分工：后者偏「读结构/填行/加边框/统一行高」，
本模块偏「按定稿规则做三线表、报告单合并、居中、去空行与交付自检」。
"""
import re
import sys
import argparse

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'

PR_ORDER = ('tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd',
            'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark')
EDGE_ORDER = ('top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'tl2br', 'tr2bl')
PPR_ORDER = ('pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
             'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
             'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct',
             'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents',
             'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
             'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange')

HEAVY = '12'      # 粗线
LIGHT = '4'       # 细线


# ----------------------------------------------------------------- 基础
def _ordered_insert(parent, el, order):
    name = el.tag.split('}')[1]
    idx = order.index(name)
    for i, ch in enumerate(parent):
        cn = ch.tag.split('}')[1]
        if cn in order and order.index(cn) > idx:
            parent.insert(i, el)
            return
    parent.append(el)


def _txt(el):
    return ''.join(x.text or '' for x in el.iter(qn('w:t')))


def _uniq_tcs(tr):
    """按 XML 实际单元格取（不重复 gridSpan 的同一格）。"""
    out, seen = [], set()
    for tc in tr.findall(qn('w:tc')):
        if id(tc) not in seen:
            seen.add(id(tc))
            out.append(tc)
    return out


def _tcPr(tc):
    pr = tc.find(qn('w:tcPr'))
    if pr is None:
        pr = OxmlElement('w:tcPr')
        tc.insert(0, pr)
    return pr


def _rows(tbl):
    return tbl.findall(qn('w:tr'))


def set_tc_text(tc, text):
    """写文字，沿用第一个 run 的字体格式；其余 run/段文字清空。"""
    ps = tc.findall(qn('w:p'))
    if not ps:
        p = OxmlElement('w:p')
        tc.append(p)
        ps = [p]
    base = ps[0]
    runs = base.findall(qn('w:r'))
    if runs:
        r0 = runs[0]
        for r in runs[1:]:
            base.remove(r)
        for ch in list(r0):
            if ch.tag != qn('w:rPr'):
                r0.remove(ch)
        t = OxmlElement('w:t')
        t.set(XML_SPACE, 'preserve')
        t.text = text
        r0.append(t)
    else:
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.set(XML_SPACE, 'preserve')
        t.text = text
        r.append(t)
        base.append(r)
    for p in ps[1:]:
        for t in p.iter(qn('w:t')):
            t.text = ''


def set_edge(tc, side, sz):
    """重设单元格某条边；sz=None 写 nil（不画线）。左右竖线不受影响。"""
    pr = _tcPr(tc)
    b = pr.find(qn('w:tcBorders'))
    if b is None:
        b = OxmlElement('w:tcBorders')
        _ordered_insert(pr, b, PR_ORDER)
    e = b.find(qn('w:' + side))
    if e is None:
        e = OxmlElement('w:' + side)
        _ordered_insert(b, e, EDGE_ORDER)
    e.attrib.clear()
    if sz is None:
        e.set(qn('w:val'), 'nil')
    else:
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'), str(sz))
        e.set(qn('w:color'), 'auto')
        e.set(qn('w:space'), '0')


def _is_continue(tc):
    pr = tc.find(qn('w:tcPr'))
    if pr is None:
        return False
    vm = pr.find(qn('w:vMerge'))
    return vm is not None and (vm.get(qn('w:val')) or 'continue') == 'continue'


def _set_vmerge(tc, val):
    pr = _tcPr(tc)
    for x in pr.findall(qn('w:vMerge')):
        pr.remove(x)
    vm = OxmlElement('w:vMerge')
    if val == 'restart':
        vm.set(qn('w:val'), 'restart')
    _ordered_insert(pr, vm, PR_ORDER)


def _clear_vmerge(tc):
    pr = tc.find(qn('w:tcPr'))
    if pr is None:
        return
    for x in pr.findall(qn('w:vMerge')):
        pr.remove(x)


# ----------------------------------------------------------------- 格式动作
def fix_three_line_borders(tbl, title_rows=(), header_rows=(), last_rows=()):
    """按行角色逐格重设上下横线：粗线只在标题下/表头上下/表底。

    延续格（vMerge continue）跳过，交给 fix_merge_continuation_borders 处理。
    """
    titles, headers, lasts = set(title_rows), set(header_rows), set(last_rows)
    n = 0
    for ri, tr in enumerate(_rows(tbl)):
        if ri in titles:
            top, bottom = None, HEAVY
        elif ri in headers:
            top, bottom = HEAVY, HEAVY
        elif ri in lasts:
            top, bottom = LIGHT, HEAVY
        else:
            top, bottom = LIGHT, LIGHT
        for tc in _uniq_tcs(tr):
            if _is_continue(tc):
                continue
            set_edge(tc, 'top', top)
            set_edge(tc, 'bottom', bottom)
            n += 1
    return n


def center_table(tbl):
    """全部单元格水平 + 垂直居中（不动字体/行距/边框）。"""
    n = 0
    for tr in _rows(tbl):
        for tc in _uniq_tcs(tr):
            for p in tc.findall(qn('w:p')):
                pr = p.find(qn('w:pPr'))
                if pr is None:
                    pr = OxmlElement('w:pPr')
                    p.insert(0, pr)
                j = pr.find(qn('w:jc'))
                if j is None:
                    j = OxmlElement('w:jc')
                    _ordered_insert(pr, j, PPR_ORDER)
                j.set(qn('w:val'), 'center')
                n += 1
            cpr = _tcPr(tc)
            va = cpr.find(qn('w:vAlign'))
            if va is None:
                va = OxmlElement('w:vAlign')
                _ordered_insert(cpr, va, PR_ORDER)
            va.set(qn('w:val'), 'center')
    return n


def normalize_post(name):
    """岗位名去掉末尾人员编号：焊接工1/焊接工2 → 焊接工。"""
    return re.sub(r'(?<=[\u4e00-\u9fa5])[0-9０-９]+$', '', name).strip()


def merge_post_column(tbl, col=1, header_rows=2, strip_number=True):
    """同岗位数据行归组后纵向合并成一个格，只写一次工种名。

    注意：会把同岗位行聚到一起（重排数据行顺序），序号/样品号随行一起移动，
    与定稿规则一致。编号信息应事先移到「采样位置/采样对象」列。
    返回 (合并的延续格数, 岗位分组数)。
    """
    dtrs = _rows(tbl)[header_rows:]
    lines = [[_txt(tc) for tc in _uniq_tcs(tr)] for tr in dtrs]
    real = [v for v in lines if any(x.strip() for x in v)]
    if strip_number:
        for v in real:
            v[col] = normalize_post(v[col])
    order, bucket = [], {}
    for v in real:
        key = v[col]
        if key not in bucket:
            bucket[key] = []
            order.append(key)
        bucket[key].append(v)
    grouped = [v for key in order for v in bucket[key]]

    for tr in dtrs:
        for tc in _uniq_tcs(tr):
            _clear_vmerge(tc)
    width = max((len(_uniq_tcs(tr)) for tr in dtrs), default=0)
    for i, tr in enumerate(dtrs):
        vals = grouped[i] if i < len(grouped) else [''] * width
        for j, tc in enumerate(_uniq_tcs(tr)):
            set_tc_text(tc, vals[j] if j < len(vals) else '')

    merged, i = 0, 0
    while i < len(grouped):
        j = i + 1
        while j < len(grouped) and grouped[i][col] and grouped[j][col] == grouped[i][col]:
            j += 1
        if grouped[i][col] and j - i > 1:
            _set_vmerge(_uniq_tcs(dtrs[i])[col], 'restart')
            for k in range(i + 1, j):
                tc = _uniq_tcs(dtrs[k])[col]
                set_tc_text(tc, '')
                _set_vmerge(tc, 'continue')
                merged += 1
        i = j
    return merged, len(order)


def fix_merge_continuation_borders(tbl, header_rows=2):
    """合并延续格内部不画横线；末行延续格 top=nil + bottom 粗线。"""
    dtrs = _rows(tbl)[header_rows:]
    last = len(dtrs) - 1
    n = 0
    for i, tr in enumerate(dtrs):
        for tc in _uniq_tcs(tr):
            if not _is_continue(tc):
                continue
            if i != last:
                cpr = _tcPr(tc)
                b = cpr.find(qn('w:tcBorders'))
                if b is not None:
                    cpr.remove(b)
            else:
                set_edge(tc, 'top', None)
                set_edge(tc, 'bottom', HEAVY)
            n += 1
    return n


def strip_blank_rows(tbl, header_rows=2):
    """删除结果表数据区的空白行，返回删除数量。"""
    dtrs = _rows(tbl)[header_rows:]
    n = 0
    for tr in dtrs:
        if not _txt(tr).strip():
            tbl.remove(tr)
            n += 1
    return n


# ----------------------------------------------------------------- 自检
def report_form_result_tables(doc):
    """定位报告单字段表内的内嵌结果表（顶层表、首格为「用人单位」、含内嵌表）。"""
    out = []
    for k in doc.element.body.iterchildren():
        if k.tag != qn('w:tbl'):
            continue
        trs0 = _rows(k)
        if not trs0 or _txt(_uniq_tcs(trs0[0])[0]).strip() != '用人单位':
            continue
        nest = k.find('.//' + qn('w:tbl'))
        if nest is not None:
            out.append((k, nest))
    return out


def audit(docx_path):
    """交付前自检：报告单数量、空行、居中、表底粗线、合并格。"""
    d = docx.Document(docx_path)
    reps = report_form_result_tables(d)
    lines = ['报告单：%d 张' % len(reps)]
    for i, (ft, nest) in enumerate(reps, 1):
        ftrs = _rows(ft)
        proj = _txt(_uniq_tcs(ftrs[1])[3]).strip() if len(ftrs) > 1 else '?'
        ntrs = _rows(nest)
        data = ntrs[2:]
        blanks = sum(1 for tr in data if not _txt(tr).strip())
        jcs, vas, cont = [], [], 0
        for tr in ntrs:
            for tc in _uniq_tcs(tr):
                if _is_continue(tc):
                    cont += 1
                cpr = _tcPr(tc)
                va = cpr.find(qn('w:vAlign'))
                vas.append(va.get(qn('w:val')) if va is not None else '-')
                for p in tc.findall(qn('w:p')):
                    pr = p.find(qn('w:pPr'))
                    j = pr.find(qn('w:jc')) if pr is not None else None
                    jcs.append(j.get(qn('w:val')) if j is not None else '-')
        def bottom(tc):
            cpr = tc.find(qn('w:tcPr'))
            b = cpr.find(qn('w:tcBorders')) if cpr is not None else None
            e = b.find(qn('w:bottom')) if b is not None else None
            return '%s/%s' % (e.get(qn('w:val')), e.get(qn('w:sz'))) if e is not None else '-'
        lastbots = [bottom(tc) for tc in _uniq_tcs(data[-1])] if data else []
        lines.append(
            '  (%d) %-12s 数据行=%d 空行=%d 居中=%s 垂直=%s 合并延续格=%d 表底=%s'
            % (i, proj, len(data), blanks,
               '全' if jcs and set(jcs) == {'center'} else '否',
               '全' if vas and set(vas) == {'center'} else '否',
               cont, '/'.join(sorted(set(lastbots)))))
    return '\n'.join(lines)


def main():
    ap = argparse.ArgumentParser(description='检测报告格式定稿校正工具（自检模式）')
    ap.add_argument('--check', metavar='DOCX', help='自检报告单：空行/居中/边框/合并格')
    a = ap.parse_args()
    if a.check:
        print(audit(a.check))
    else:
        ap.print_help()


if __name__ == '__main__':
    sys.exit(main())
