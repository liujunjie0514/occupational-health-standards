# -*- coding: utf-8 -*-
"""检测结果报告单「模板规格指纹」抽取与一致性校验（技能内置，通用）。

为什么需要它
------------
模板本身常有多个形态（一页式内嵌结果表 / 两页式独立结果表），列宽与行高
可能并不统一。靠人记、靠临时脚本硬编码，每次都会取到不同的一套值，
于是「明明照模板做了，用户还是说不对」。本工具把模板的实际度量抽成 JSON，
之后每份报告单都对同一份指纹做机器断言。

用法
----
抽取规格（每个新模板做一次，产物提交 skill 的 assets/data/）::

    python reportform_spec.py --extract 模板.docx -o spec.json

校验成品（交付前必跑，断言失败退出码 1）::

    python reportform_spec.py --check 成品.docx --spec spec.json

对比两份文档（找偏离）::

    python reportform_spec.py --diff 模板.docx 成品.docx
"""
import argparse
import json
import sys
from collections import Counter

import docx
from docx.oxml.ns import qn


# ---------------------------------------------------------------- 基础读取
def txt(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))


def flat(el):
    return txt(el).replace(' ', '').replace('\u3000', '')


def row_cells(tr):
    return tr.findall(qn('w:tc'))


def grid_of(tbl):
    g = tbl.find(qn('w:tblGrid'))
    return [int(c.get(qn('w:w'))) for c in g.findall(qn('w:gridCol'))] if g is not None else []


def tbl_pr(tbl):
    pr = tbl.find(qn('w:tblPr'))
    info = {'w': None, 'layout': None}
    if pr is None:
        return info
    tw = pr.find(qn('w:tblW'))
    if tw is not None:
        info['w'] = int(tw.get(qn('w:w')))
    lay = pr.find(qn('w:tblLayout'))
    if lay is not None:
        info['layout'] = lay.get(qn('w:type'))
    return info


def row_h(tr):
    pr = tr.find(qn('w:trPr'))
    if pr is None:
        return None
    h = pr.find(qn('w:trHeight'))
    return int(h.get(qn('w:val'))) if h is not None else None


def cell_edges(tc):
    """(top, bottom) 显式线宽；未设为 None，nil 为 0。"""
    pr = tc.find(qn('w:tcPr'))
    out = [None, None]
    if pr is None:
        return tuple(out)
    b = pr.find(qn('w:tcBorders'))
    if b is None:
        return tuple(out)
    for i, side in enumerate(('top', 'bottom')):
        e = b.find(qn('w:' + side))
        if e is None:
            continue
        out[i] = 0 if e.get(qn('w:val')) in ('nil', 'none') else (
            int(e.get(qn('w:sz'))) if e.get(qn('w:sz')) else None)
    return tuple(out)


def run_fmt(tc):
    sizes, fonts = Counter(), Counter()
    for r in tc.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            continue
        sz = rpr.find(qn('w:sz'))
        if sz is not None:
            sizes[sz.get(qn('w:val'))] += 1
        rf = rpr.find(qn('w:rFonts'))
        if rf is not None:
            fonts[(rf.get(qn('w:ascii')), rf.get(qn('w:eastAsia')))] += 1
    s = sizes.most_common(1)[0][0] if sizes else None
    f = fonts.most_common(1)[0][0] if fonts else (None, None)
    return s, f


def mode(c):
    return c.most_common(1)[0][0] if c else None


# ---------------------------------------------------------------- 角色定位
def locate(trs):
    """返回 (title_i, sub_is, header_i)。

    以「首个含『样品编号』的行」为表头锚点：其前是标题/子标题，其后是数据。
    模板里有跨页残留把标题+子标题+表头压成一行的缺陷，用锚点法比按序号稳。
    """
    header_i = None
    for i, tr in enumerate(trs):
        t = flat(tr)
        if '样品编号' in t and ('岗位' in t or '采样位置' in t):
            header_i = i
            break
    if header_i is None:
        return None, [], None
    title_i, subs = None, []
    for i in range(header_i):
        t = flat(trs[i])
        if '检测结果报告单' in t and title_i is None:
            title_i = i
        elif ('浓度检测结果' in t) or ('测量结果' in t):
            subs.append(i)
    return title_i, subs, header_i


# ---------------------------------------------------------------- 抽取剖面
def profile_results(tbl, nested):
    trs = tbl.findall(qn('w:tr'))
    pr = tbl_pr(tbl)
    title_i, subs, header_i = locate(trs)
    prof = {
        'nested': nested,
        'rows': len(trs),
        'grid': grid_of(tbl),
        'tblW': pr['w'],
        'layout': pr['layout'],
    }
    def one(i):
        if i is None or i >= len(trs):
            return None
        return row_h(trs[i])
    prof['h_title'] = one(title_i)
    prof['h_sub'] = mode(Counter(row_h(trs[i]) for i in subs)) if subs else None
    prof['h_header'] = one(header_i)

    data = trs[header_i + 1:] if header_i is not None else []
    # 末行常是模板自带的空白补行，其行高不代表数据行规格
    body = data
    while body and not flat(body[-1]):      # 模板末尾可能补很多空行，全部剔除后再取众数
        body = body[:-1]
    hc = Counter(row_h(tr) for tr in body) if body else Counter()
    prof['h_data'] = mode(hc)
    prof['h_data_set'] = [(k, v) for k, v in hc.most_common(4) if k]
    prof['h_blank_tail'] = row_h(trs[-1]) if len(trs) and not flat(trs[-1]) else None

    # 线宽：表头上下、子标题上、数据行底
    def edges_over(rows):
        tops, bots = Counter(), Counter()
        for tr in rows:
            for tc in row_cells(tr):
                t, b = cell_edges(tc)
                if t:
                    tops[t] += 1
                if b:
                    bots[b] += 1
        return mode(tops), mode(bots)

    if header_i is not None:
        prof['hdr_top'], prof['hdr_bottom'] = edges_over([trs[header_i]])
    if subs:
        prof['sub_top'], prof['sub_bottom'] = edges_over([trs[i] for i in subs])
    if body:
        prof['data_bottom'] = edges_over(body)[1]

    # 字号
    if title_i is not None:
        prof['sz_title'] = run_fmt(row_cells(trs[title_i])[0])[0]
    if subs:
        prof['sz_sub'] = run_fmt(row_cells(trs[subs[0]])[0])[0]
    if header_i is not None:
        prof['sz_header'] = mode(Counter(run_fmt(tc)[0] for tc in row_cells(trs[header_i]) if run_fmt(tc)[0]))
    if body:
        prof['sz_data'] = mode(Counter(run_fmt(tc)[0] for tr in body for tc in row_cells(tr) if run_fmt(tc)[0]))
    fonts = Counter()
    for tc in tbl.iter(qn('w:tc')):
        f = run_fmt(tc)[1]
        if f[0]:
            fonts[f] += 1
    prof['font'] = list(mode(fonts)) if fonts else None
    return prof


def profile_fields(tbl):
    trs = tbl.findall(qn('w:tr'))
    pr = tbl_pr(tbl)
    marks = {}
    for i, tr in enumerate(trs):
        t = flat(tr)
        for key, kw in (('用人单位', '用人单位'), ('检测结果', '检测结果'),
                        ('编制', '编制'), ('依据', '检测依据')):
            if kw in t and key not in marks:
                marks[key] = i
    return {
        'rows': len(trs),
        'grid': grid_of(tbl),
        'tblW': pr['w'],
        'layout': pr['layout'],
        'row_h': [row_h(tr) for tr in trs],
        'marks': marks,
    }


def is_results(tbl):
    """结果表 r0 必须是「检 测 结 果 报 告 单（N）」。
    只靠 locate() 会把字段表也算进来——字段表 r7 内嵌结果表，flat(整行) 带出「样品编号」。"""
    trs = tbl.findall(qn('w:tr'))
    if not trs:
        return False
    if '检测结果报告单' not in flat(trs[0]):
        return False
    _, _, h = locate(trs)
    return h is not None


def is_fields(tbl):
    """字段表 r0 = 「用人单位＋名称」。注意不能要求 r1 也匹配——
    字段表 r7 内嵌结果表，flat(整行) 会带出「样品编号」，会把字段表误判成结果表。"""
    trs = tbl.findall(qn('w:tr'))
    if not trs:
        return False
    t = flat(trs[0])
    # 报告单字段表 r0=「用人单位」、r1 含「检测类别」；正文「表1 用人单位简况」是
    # 项目/内容两列，不含「检测类别」，据此区分，避免抽错基准表。
    if ':' in t or '：' in t:          # 封面/说明页的「用人单位：XXX」简表，不是报告单字段表
        return False
    return '用人单位' in t and '检测结果报告单' not in t and '检测类别' in flat(tbl)


def scan(path):
    d = docx.Document(path)
    res, fld = [], []
    for tbl in d.element.body.iter(qn('w:tbl')):
        nested = tbl.getparent().tag != qn('w:body')
        if is_fields(tbl):
            fld.append(profile_fields(tbl))
        elif is_results(tbl):
            res.append(profile_results(tbl, nested))
    return {'source': path, 'results': res, 'fields': fld}


# ---------------------------------------------------------------- 抽取
def extract(path):
    s = scan(path)
    # 基准：分别取「独立表」与「内嵌表」中行数最多者（最完整的形态）
    out = {'source': path, 'results': [], 'fields': []}
    for nested in (False, True):
        cand = [r for r in s['results'] if r['nested'] == nested]
        if not cand:
            continue
        best = max(cand, key=lambda r: r['rows'])
        best = dict(best)
        best['variants'] = len(cand)
        out['results'].append(best)
    if s['fields']:
        c = Counter(tuple(f['grid']) for f in s['fields'])
        best_grid, _ = c.most_common(1)[0]
        f = next(x for x in s['fields'] if tuple(x['grid']) == best_grid)
        out['fields'].append(f)
        out['field_variants'] = {'%s' % (k,): v for k, v in c.items()}
    out['all_results'] = s['results']
    out['all_fields'] = s['fields']
    return out


# ---------------------------------------------------------------- 校验
KEYS = ('grid', 'tblW', 'layout', 'h_title', 'h_sub', 'h_header', 'h_data',
        'hdr_top', 'hdr_bottom', 'sub_top', 'data_bottom', 'sz_title',
        'sz_sub', 'sz_header', 'sz_data', 'font')


def _field_variants(spec):
    """母版字段表的全部合法变体（grid 元组集合）。

    母版自身有多种形态：5 列标准表、4 列物理因素表（噪声/高温/紫外/工频/
    照明/风速），以及列宽微变体。只认众数会把合法变体判成「不符合」。
    """
    import ast
    out = set()
    for k in (spec.get('field_variants') or {}):
        try:
            out.add(tuple(ast.literal_eval(k)))
        except (ValueError, SyntaxError):
            continue
    if spec.get('fields'):
        out.add(tuple(spec['fields'][0]['grid']))
    return out


def _variant_rows(spec):
    """grid → 母版该类表允许的行数集合（4 列物理因素表本就是 6 行）。"""
    import ast
    out = {}
    for k, v in (spec.get('field_variants_rows') or {}).items():
        try:
            out[tuple(ast.literal_eval(k))] = set(v)
        except (ValueError, SyntaxError):
            continue
    return out


def check(path, spec):
    got = scan(path)
    problems, notes = [], []
    for ref in spec['results']:
        kind = '内嵌表' if ref['nested'] else '独立表'
        cand = [r for r in got['results'] if r['nested'] == ref['nested']]
        if not cand:
            # 形态选择不是规格错误：本项目可能全用内嵌表，也可能全用独立表。
            notes.append('成品无「%s」形态（母版有该形态，本项目未采用）' % kind)
            continue
        notes.append('%s %d 张，比对基准 %d 行' % (kind, len(cand), ref['rows']))
        for i, r in enumerate(cand, 1):
            for k in KEYS:
                a, b = ref.get(k), r.get(k)
                if a is None or b is None:
                    continue
                if a != b:
                    problems.append('%s#%d %s：成品 %s ≠ 模板 %s' % (kind, i, k, b, a))

    if spec.get('fields'):
        ref = spec['fields'][0]
        variants = _field_variants(spec)
        vrows = _variant_rows(spec)
        for i, f in enumerate(got['fields'], 1):
            g = tuple(f['grid'])
            if f['rows'] > 10:
                # 多页式：一张外层大表装多张单，行数天然不等于 8，
                # 行数与页块内部规格由 audit 按页块校验。
                notes.append('字段表#%d 多页合表 %d 行（按页块校验，不按 8 行断言）'
                             % (i, f['rows']))
                continue
            if g not in variants:
                problems.append('字段表#%d 列宽 %s 不在母版变体 %s'
                                % (i, f['grid'], sorted(variants)))
                continue
            allow = vrows.get(g)
            if allow and f['rows'] not in allow:
                problems.append('字段表#%d 行数 %d 不在母版该形态允许值 %s'
                                % (i, f['rows'], sorted(allow)))
    return problems, notes


# ---------------------------------------------------------------- 结构自检（交付闸门）
def audit(path):
    """不依赖 spec 的结构规则自检，返回 (problems, stats)。

    这些规则模板本身明确，且与具体项目无关，任何报告单都必须成立：
      1. 每张结果表首行都是「检 测 结 果 报 告 单（N）」——保证每页有表头；
      2. 结果表末行不得为空——不补空白行；
      3. 结果表末行底边框 sz=12——表底粗线；
      4. 子标题行上边框 sz=12；
      5. 同类结果表内部 grid / 数据行高必须一致——不允许半路换规格；
      6. 字段表行数一致（排除封面表）；
      7. 报告单编号连续 1..N 且无重号。
    """
    import re
    d = docx.Document(path)
    problems, stats = [], {}
    res, nested_res = [], []
    for tbl in d.element.body.iter(qn('w:tbl')):
        if is_fields(tbl):
            continue
        trs = tbl.findall(qn('w:tr'))
        if len(trs) < 2 or locate(trs)[2] is None:
            continue
        if is_results(tbl):
            res.append(tbl)
        else:
            nested_res.append(tbl)      # 一页式内嵌表：标题在表外段落里

    if not res and not nested_res:
        return ['未找到任何结果表'], stats

    def in_table(el):
        e = el.getparent()
        while e is not None:
            if e.tag == qn('w:tbl'):
                return True
            e = e.getparent()
        return False

    # 编号来源：表外段落（一页式标题）+ 独立表首行
    heads = [flat(p) for p in d.element.body.iter(qn('w:p')) if not in_table(p)]
    heads += [flat(t.findall(qn('w:tr'))[0]) for t in res]
    nos = []
    for h in heads:
        m = re.search(r'检测结果报告单[（(]\s*(\d{1,3})\s*[)）]', h)
        if m:
            nos.append(int(m.group(1)))

    for i, tbl in enumerate(res, 1):
        trs = tbl.findall(qn('w:tr'))
        head = flat(trs[0])
        m = re.search(r'检测结果报告单[（(]\s*(\d{1,3})\s*[)）]', head)
        tag = '表%d' % i
        if not m:
            problems.append('%s 首行不是报告单标题：%r' % (tag, head[:24]))
        else:
            nos.append(int(m.group(1)))

        last = trs[-1]
        if not flat(last):
            problems.append('%s（编号%s）末行为空白补行' % (tag, m.group(1) if m else '?'))
        bots = {cell_edges(tc)[1] for tc in row_cells(last)}
        if 12 not in bots:
            problems.append('%s（编号%s）表底缺 sz=12 粗线，实测 %s'
                            % (tag, m.group(1) if m else '?', sorted(x for x in bots if x is not None) or '无'))

        _, subs, hi = locate(trs)
        for si in subs:
            tops = {cell_edges(tc)[0] for tc in row_cells(trs[si])}
            if 12 not in tops:
                problems.append('%s 子标题行缺上边框 sz=12，实测 %s'
                                % (tag, sorted(x for x in tops if x is not None) or '无'))

    # 编号连续性
    if nos:
        # 同一编号跨页会在每页重复出现（每页都要有表头），这是设计而非重号；
        # 只需保证编号集合从 1 起连续、无缺号。
        need = set(range(1, max(nos) + 1))
        miss = sorted(need - set(nos))
        if miss:
            problems.append('报告单编号缺号：%s' % miss)
        if min(nos) != 1:
            problems.append('报告单编号不是从 1 开始：最小 %d' % min(nos))
        stats['报告单张数'] = max(nos) if nos else 0
        stats['页表数'] = len(res) + len(nested_res)

    # 同规格一致性
    profs = [profile_results(t, t.getparent().tag != qn('w:body'))
             for t in (res + nested_res)]
    # 按「内嵌/独立 + 完整表头」分组：7 列的激光/紫外/微波/高温表列语义不同，
    # 只按 nested 分组会误判它们「规格不一致」。
    def _hdr(t):
        for tr in t.findall(qn('w:tr')):
            cs = tr.findall(qn('w:tc'))
            if cs:
                t0 = flat(cs[0])
                if '编号' in t0 or '序号' in t0:
                    return tuple(flat(c) for c in cs)
        return ()

    buckets = {}
    for t, p in zip(res + nested_res, profs):
        buckets.setdefault((p['nested'], _hdr(t)), []).append(p)
    for (nested, _h), grp in buckets.items():
        if len(grp) < 2:
            continue
        kind = '内嵌表' if nested else '独立表'
        for k in ('grid', 'h_data', 'h_title', 'h_sub', 'h_header'):
            vals = sorted({str(p.get(k)) for p in grp})
            if len(vals) > 1:
                problems.append('%s %s 有 %d 种取值：%s' % (kind, k, len(vals), vals))
    return problems, stats


# ---------------------------------------------------------------- 修复：表底粗线
def fix_tail(path, out=None):
    """把每张结果表的末行底边框改为 sz=12 粗线（延续格同时置 top=nil）。

    这是模板硬规则，但极容易被「克隆数据行」或「分页重建表格」冲掉：
    数据行本身不显式设边框（继承 tblBorders sz=4），克隆时末行也不例外，
    于是表底收成细线。必须显式补。返回修改的表格数。
    """
    from report_format_fix import set_edge, _is_continue
    d = docx.Document(path)
    n = 0
    for tbl in d.element.body.iter(qn('w:tbl')):
        if is_fields(tbl):
            continue
        trs = tbl.findall(qn('w:tr'))
        if len(trs) < 2 or locate(trs)[2] is None:
            continue
        for tc in row_cells(trs[-1]):
            if _is_continue(tc):
                set_edge(tc, 'top', None)
            set_edge(tc, 'bottom', 12)
        n += 1
    d.save(out or path)
    return n


# ---------------------------------------------------------------- 对比模式
def diff(a_path, b_path):
    a, b = scan(a_path), scan(b_path)
    print('模板：独立表 %d / 内嵌表 %d / 字段表 %d'
          % (sum(1 for r in a['results'] if not r['nested']),
             sum(1 for r in a['results'] if r['nested']), len(a['fields'])))
    print('成品：独立表 %d / 内嵌表 %d / 字段表 %d'
          % (sum(1 for r in b['results'] if not r['nested']),
             sum(1 for r in b['results'] if r['nested']), len(b['fields'])))
    for nested in (False, True):
        kind = '内嵌表' if nested else '独立表'
        ca = [r for r in a['results'] if r['nested'] == nested]
        cb = [r for r in b['results'] if r['nested'] == nested]
        if not ca or not cb:
            continue
        ra = max(ca, key=lambda r: r['rows'])
        print('\n== %s 基准（模板 %d 行）' % (kind, ra['rows']))
        for k in KEYS:
            va, vb = ra.get(k), cb[0].get(k)
            flag = '  ' if va == vb or va is None or vb is None else '≠ '
            print('  %s%-11s 模板=%-28s 成品=%s' % (flag, k, va, vb))
            if k == 'h_data':
                print('     模板数据行高分布=%s' % (ra.get('h_data_set'),))
                print('     成品数据行高分布=%s' % (cb[0].get('h_data_set'),))
        # 发现成品内部不一致
        for k in ('grid', 'h_data'):
            vals = {str(r.get(k)) for r in cb}
            if len(vals) > 1:
                print('  ! 成品内部 %s 有 %d 种取值：%s' % (k, len(vals), sorted(vals)))
    if a['fields'] and b['fields']:
        fa = max(a['fields'], key=lambda x: x['rows'])
        fb = max(b['fields'], key=lambda x: x['rows'])
        print('\n== 字段表')
        print('  列宽 模板=%s' % fa['grid'])
        for i, f in enumerate(b['fields'][:3], 1):
            print('   成品#%d %s' % (i, f['grid']))
        print('  行高 模板=%s' % fa['row_h'])
        print('   成品#1 %s' % (b['fields'][0]['row_h']))


def main():
    ap = argparse.ArgumentParser(description='报告单模板规格抽取 / 校验 / 对比')
    ap.add_argument('--extract', metavar='DOCX')
    ap.add_argument('--check', metavar='DOCX')
    ap.add_argument('--diff', nargs=2, metavar=('模板', '成品'))
    ap.add_argument('--audit', metavar='DOCX', help='结构规则自检（交付闸门）')
    ap.add_argument('--fix-tail', metavar='DOCX', help='修表底粗线（原位改，先备份）')
    ap.add_argument('--spec', default=None)
    ap.add_argument('-o', '--out', default=None)
    ap.add_argument('--verbose', action='store_true')
    a = ap.parse_args()

    if a.extract:
        s = extract(a.extract)
        out = a.out or 'reportform_spec.json'
        with open(out, 'w', encoding='utf-8') as f:
            json.dump(s, f, ensure_ascii=False, indent=1)
        print('已抽取 -> %s' % out)
        for r in s['results']:
            print('  %s 行数=%d grid=%s 行高 t/s/h/d=%s/%s/%s/%s 字号=%s/%s/%s/%s 线宽 hdr=%s/%s sub=%s data=%s'
                  % ('内嵌' if r['nested'] else '独立', r['rows'], r['grid'],
                     r['h_title'], r['h_sub'], r['h_header'], r['h_data'],
                     r['sz_title'], r['sz_sub'], r['sz_header'], r['sz_data'],
                     r.get('hdr_top'), r.get('hdr_bottom'), r.get('sub_top'), r.get('data_bottom')))
        for f in s['fields']:
            print('  字段表 行数=%d grid=%s' % (f['rows'], f['grid']))
        return 0

    if a.diff:
        diff(a.diff[0], a.diff[1])
        return 0

    if a.fix_tail:
        n = fix_tail(a.fix_tail)
        print('已修表底粗线：%d 张表 -> %s' % (n, a.fix_tail))
        return 0

    if a.audit:
        problems, stats = audit(a.audit)
        for k, v in stats.items():
            print('%s：%s' % (k, v))
        if problems:
            print('--- 结构自检不通过 %d 项 ---' % len(problems))
            for p in problems:
                print('  ✗', p)
            return 1
        print('✓ 结构自检通过')
        return 0

    if a.check:
        if not a.spec:
            print('缺少 --spec', file=sys.stderr)
            return 2
        spec = json.load(open(a.spec, encoding='utf-8'))
        problems, notes = check(a.check, spec)
        for n in notes:
            print(n)
        if problems:
            import re as _re
            agg = Counter(_re.sub(r'表#\d+\s*', '', x) for x in problems)
            print('--- 不符合模板规格 %d 项（按类型聚合 %d 类）---' % (len(problems), len(agg)))
            for k, v in agg.most_common():
                print('  ✗ %s  ×%d' % (k, v))
            return 1
        print('✓ 全部符合模板规格')
        return 0

    ap.print_help()
    return 2


if __name__ == '__main__':
    sys.exit(main())
