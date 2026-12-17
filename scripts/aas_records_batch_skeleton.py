# -*- coding: utf-8 -*-
"""JSJL-020 分析记录表 / JSJL-031 数据转换表批量生成骨架（脱敏）。
换项目只改下面「项目数据」段，生成逻辑（本文件其余部分）不动。
完整规则见 rules/11-分析记录表与数据转换表批量生成.md。
"""
import os, shutil, copy, sys
from decimal import Decimal, ROUND_HALF_EVEN
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.table import _Cell
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL

BASE_DIR = 'D:/桌面/实验记录/原吸/新版分析记录/2026年检测记录'
M309_DIR = BASE_DIR + '/〔母版企业目录〕'
AA_TPL = M309_DIR + '/BHLWS-JSJL-020原子吸收光谱分析记录表-Na-〔上机日〕.docx'
DC_TPL = M309_DIR + '/氢氧化钠-化学有害因素检测结果数据转换记录表-〔上机日〕.docx'

# ---------------- 项目数据（换项目只改这一段） ----------------
# 曲线：从谱图校准曲线抄 r / 方程 / 6 个吸光度 / 标准应用液配制日期，保留 4 位小数
CURVE = dict(r='0.9995', eq='A=0.0880C+0.0041',
             abs=['0.0011','0.0509','0.0960','0.1333','0.1786','0.2686'],
             date='2026 年 12 月 10日')
# 样品空白号：采样单写明且谱图出现的编号，按谱图顺序；多天采样按日期前缀分组，
# 空白号插在当天样品最前面。编号被截断无法确认的留空，保留模板"空白样品/空白加标"两行。
BLANK_IDS = {'XXX': []}
BLANK_BY_DAY = {}   # 例：{'XXX': {'YYMMDD': ['YYMMDDxxx','YYMMDDyyy']}}
STD_BATCH = {}      # 用户手改的实际批号，只替换模板 run 后四位：{'XXX': '24126'}

PROJECTS = []
def P(**kw):
    PROJECTS.append(kw)

# 一条示例（字段含义见 rules/11）：
# P(key='XXX', proj='BHLWS-JC-2026-XXX', item='氢氧化钠', carbonate=False,
#   company='〔用人单位〕', company020='〔用人单位〕', category='其他',
#   send='2026年X月X日', test='2026年X月X日', curve=CURVE,
#   blank='-0.0039', spike='1.0091',
#   v0s=[('YYMMDDxxx', 25.0, False)],   # (编号, VT, 是否需温压换算)
#   rows031=[('YYMMDDxxx','〔部门〕','〔岗位〕','〔采样点〕','操作5','10')])

# ---------------- 计算 V0 / LOQ ----------------
for p in PROJECTS:
    k = 2.30 if p['carbonate'] else 1.74
    p['k'] = k
    # v0s: (no, VT, need_conv)
    p['calc'] = {}
    p['order_v0'] = []
    for no, vt, need in p['v0s']:
        v0 = conv_v0(vt) if need else r1(vt)
        loq = loq_of(v0, k)
        p['calc'][no] = (v0, loq)
        if v0 not in p['order_v0']:
            p['order_v0'].append(v0)

# ---------------- 020 生成 ----------------
def replace_project(elem, old, new):
    for t in elem.iter(qn('w:t')):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)

def _drop_extra_paras(cell, keep):
    for q in cell.paragraphs[keep:]:
        q._p.getparent().remove(q._p)

def ensure_paras(cell, n):
    while len(cell.paragraphs) < n:
        src = copy.deepcopy(cell.paragraphs[0]._p)
        cell._tc.append(src)

def cell_set(cell, text):
    ensure_paras(cell, 1)
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ''
    elif text:
        p.add_run(text)
    _drop_extra_paras(cell, 1)

def cell_set_lines(cell, lines):
    n = max(1, len(lines))
    ensure_paras(cell, n)
    ps = cell.paragraphs
    for i in range(n):
        line = lines[i] if i < len(lines) else ''
        p = ps[i]
        if p.runs:
            p.runs[0].text = line
            for r in p.runs[1:]:
                r.text = ''
        elif line:
            p.add_run(line)
    _drop_extra_paras(cell, n)

def style_center(cell):
    for p in cell.paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

def set_category(cell, category):
    p = cell.paragraphs[0]
    runs = p.runs
    # 期望结构：run0=□, run1='评价 ', run2=□, run3='定期 ', run4=☑/□, run5='其他___'
    assert len(runs) >= 6 and '评价' in runs[1].text and '定期' in runs[3].text, [r.text for r in runs]
    runs[0].text = '□'
    runs[1].text = '评价 '
    if category == '定期':
        runs[2].text = '☑'
        runs[3].text = '定期 '
        runs[4].text = '□'
    else:
        runs[2].text = '□'
        runs[3].text = '定期 '
        runs[4].text = '☑'
    runs[5].text = '其他___'

def build_020(p):
    outdir = os.path.join(BASE_DIR, p['dir'])
    os.makedirs(outdir, exist_ok=True)
    suffix = p['test'].replace('年', '-').replace('月', '-').replace('日', '').split('-')[-2:]
    date_suffix = ''.join(f'{int(x):02d}' for x in suffix)
    if p['carbonate']:
        aa_name = f'BHLWS-JSJL-020原子吸收光谱分析记录表-碳酸钠-{date_suffix}.docx'
        dc_name = f'碳酸钠-化学有害因素检测结果数据转换记录表-{date_suffix}.docx'
    else:
        aa_name = f'BHLWS-JSJL-020原子吸收光谱分析记录表-Na-{date_suffix}.docx'
        dc_name = f'氢氧化钠-化学有害因素检测结果数据转换记录表-{date_suffix}.docx'
    aa_out = os.path.join(outdir, aa_name)
    shutil.copy(AA_TPL, aa_out)
    d = Document(aa_out)
    # 段落项目编号
    for para in d.paragraphs:
        replace_project(para._p, 'BHLWS-JC-2026-309', p['proj'])

    t0, t1, t2 = d.tables[0], d.tables[1], d.tables[2]

    # ---- 表0 第1页 ----
    r0 = t0.rows[0]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r0[1], t0.rows[0]), p['company020'])
    set_category(_Cell(r0[3], t0.rows[0]), p['category'])

    r1 = t0.rows[1]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r1[1], t0.rows[1]), p['item'])

    # 标准溶液批号（用户指定项目保留实际批号）
    if p['key'] in STD_BATCH:
        std_cell = _Cell(t0.rows[7]._tr.findall(qn('w:tc'))[1], t0.rows[7])
        digits = STD_BATCH[p['key']]
        for run in std_cell.paragraphs[0].runs:
            if run.text == '6082':
                # 模板 run 已带批号首位“2”，此处只替换后四位
                run.text = digits[1:] if digits.startswith('2') else digits

    # 标准应用液配制日期
    r14 = t0.rows[14]._tr.findall(qn('w:tc'))
    c14 = _Cell(r14[1], t0.rows[14])
    found = False
    for para in c14.paragraphs:
        for run in para.runs:
            if '2026 年 12 月 19日' in run.text:
                run.text = run.text.replace('2026 年 12 月 19日', p['curve']['date'])
                found = True
    assert found, '标准应用液日期未替换 ' + p['key']

    # 吸光度行
    r18 = t0.rows[18]._tr.findall(qn('w:tc'))
    for i, v in enumerate(p['curve']['abs']):
        cell_set(_Cell(r18[1 + i], t0.rows[18]), v)
    cell_set(_Cell(r18[7], t0.rows[18]), '—')

    # 相关系数 / 方程
    r19 = t0.rows[19]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r19[1], t0.rows[19]), p['curve']['r'])
    cell_set(_Cell(r19[3], t0.rows[19]), p['curve']['eq'])

    # ---- 表1 第2页 ----
    r = t1.rows[0]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r[1], t1.rows[0]), p['item'])
    cell_set(_Cell(r[3], t1.rows[0]), p['company020'])
    r = t1.rows[1]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r[1], t1.rows[1]), p['send'])
    cell_set(_Cell(r[3], t1.rows[1]), p['test'])

    # 空白样品 / 空白加标
    r5 = t1.rows[5]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r5[4], t1.rows[5]), '＜0.07')
    cell_set(_Cell(r5[5], t1.rows[5]), '—')
    r6 = t1.rows[6]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r6[4], t1.rows[6]), p['spike'])
    cell_set(_Cell(r6[5], t1.rows[6]), '—')

    # 第2页 8 个槽位：先按谱图顺序列出编号的样品空白，再列空气样品
    # 空白行与 309 定版一致：V0=—，测定量＜0.07，结果=未检出
    blanks = BLANK_IDS[p['key']]
    by_day = BLANK_BY_DAY.get(p['key'])
    if by_day:
        entries = []
        done = set()
        for no, _, _ in p['v0s']:
            pref = no[:6]
            if pref in by_day and pref not in done:
                entries += [('blank', b) for b in by_day[pref]]
                done.add(pref)
            entries.append(('sample', no))
        for pref, ids in by_day.items():
            if pref not in done:
                entries += [('blank', b) for b in ids]
    else:
        entries = [('blank', no) for no in blanks] + [('sample', no) for no, _, _ in p['v0s']]
    for i in range(8):
        row = t1.rows[7 + i]
        tcs = row._tr.findall(qn('w:tc'))
        if i < len(entries):
            kind, no = entries[i]
            if kind == 'blank':
                vals = [no, '—', '10.0', '—', '＜0.07', '未检出']
            else:
                v0, loq = p['calc'][no]
                vals = [no, f'{v0:.1f}', '10.0', '—', '＜0.07', f'＜{loq:.2f}']
        else:
            vals = ['', '', '', '', '', '']
        for j, v in enumerate(vals):
            cell_set(_Cell(tcs[j], row), v)
            style_center(_Cell(tcs[j], row))

    # 计算公式 K
    f_tcs = t1.rows[16]._tr.findall(qn('w:tc'))
    fcell = _Cell(f_tcs[1], t1.rows[16])
    ktxt = 'K：2.30' if p['carbonate'] else 'K：1.74'
    for para in fcell.paragraphs:
        for run in para.runs:
            if 'K：1.74' in run.text:
                run.text = run.text.replace('K：1.74', ktxt)
    # 备注
    rem = _Cell(t1.rows[17]._tr.findall(qn('w:tc'))[1], t1.rows[17])
    loqs = [loq_of(v, p['k']) for v in p['order_v0']]
    vols = [f'{v:.1f}' for v in p['order_v0']]
    item = p['item']
    if len(loqs) == 1:
        tail = f'（以采集{vols[0]} L空气样品计）、'
        second = f'本方法{item}最低定量浓度 {loqs[0]:.2f} mg/m'
    else:
        vals_txt = ''.join(f'、{x:.2f} mg/m3' for x in loqs[1:])
        vols_txt = '、'.join(f'{v} L' for v in vols)
        tail = f'（以分别采集{vols_txt}空气样品计）、'
        second = f'本方法{item}最低定量浓度 {loqs[0]:.2f} mg/m'
    # 构造完整第二段文本并拆成 3 run（mg/m + 上标3 + 余下）
    rest = '3' + vals_txt + tail if False else None
    after_sup = ''
    if len(loqs) > 1:
        after_sup = ''.join(f'、{x:.2f} mg/m3' for x in loqs[1:]) + tail
    else:
        after_sup = tail
    ps = rem.paragraphs
    assert len(ps) == 2, len(ps)
    p0 = ps[0]
    cell_set_lines(rem, ['本方法定量下限  0.07  µg/mL（按Na计）', second + '3' + after_sup])
    # 重设第二段 run 上标
    p1 = rem.paragraphs[1]
    runs = p1.runs
    assert len(runs) >= 3, [r.text for r in runs]
    runs[0].text = second
    runs[1].text = '3'
    runs[1].font.superscript = True
    runs[2].text = after_sup
    for r_ in runs[3:]:
        r_.text = ''

    # ---- 表2 第3页 ----
    r = t2.rows[0]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r[1], t2.rows[0]), p['item'])
    cell_set(_Cell(r[3], t2.rows[0]), p['company020'])
    rest_s = entries[8:]
    for i in range(27):
        row = t2.rows[2 + i]
        tcs = row._tr.findall(qn('w:tc'))
        if i < len(rest_s):
            kind, no = rest_s[i]
            if kind == 'blank':
                vals = [no, '—', '10.0', '—', '＜0.07', '未检出']
            else:
                v0, loq = p['calc'][no]
                vals = [no, f'{v0:.1f}', '10.0', '—', '＜0.07', f'＜{loq:.2f}']
        else:
            vals = ['', '', '', '', '', '']
        for j, v in enumerate(vals):
            cell_set(_Cell(tcs[j], row), v)
            style_center(_Cell(tcs[j], row))

    # 样品+空白总数 <= 8 时无续页，删除第 3 页（续页标题段及表 2）
    if len(entries) <= 8:
        body = d.element.body
        seen = False
        start = None
        for ch in list(body):
            if ch is t1._tbl:
                seen = True
                continue
            if seen and ch.tag == qn('w:p'):
                pPr = ch.find(qn('w:pPr'))
                if pPr is not None and pPr.find(qn('w:pageBreakBefore')) is not None:
                    start = ch
                    break
        assert start is not None, '未找到续页标题 ' + p['key']
        remove = False
        for ch in list(body):
            if ch is start:
                remove = True
            if remove and ch.tag != qn('w:sectPr'):
                body.remove(ch)

    d.save(aa_out)
    return aa_out, dc_name

# ---------------- 031 生成 ----------------
def tighten(p):
    pPr = p._p.get_or_add_pPr()
    sp = pPr.find(qn('w:spacing'))
    if sp is None:
        sp = OxmlElement('w:spacing')
        pPr.append(sp)
    sp.set(qn('w:line'), '220')
    sp.set(qn('w:lineRule'), 'exact')
    sp.set(qn('w:before'), '0')
    sp.set(qn('w:after'), '0')

def clear_vmerge(tc):
    tcPr = tc.tcPr
    if tcPr is not None:
        for vm in tcPr.findall(qn('w:vMerge')):
            tcPr.remove(vm)

def add_vmerge(tc, restart):
    tcPr = tc.tcPr
    if tcPr is None:
        tcPr = OxmlElement('w:tcPr')
        tc.insert(0, tcPr)
    clear_vmerge(tc)
    vm = OxmlElement('w:vMerge')
    if restart:
        vm.set(qn('w:val'), 'restart')
    # 插到 gridSpan/hMerge 之后
    ref = None
    for tag in ('w:cnfStyle', 'w:tcW', 'w:gridSpan', 'w:hMerge'):
        e = tcPr.find(qn(tag))
        if e is not None:
            ref = e
    if ref is not None:
        ref.addnext(vm)
    else:
        tcPr.insert(0, vm)

def build_031(p):
    outdir = os.path.join(BASE_DIR, p['dir'])
    os.makedirs(outdir, exist_ok=True)
    date_suffix = p['test'].replace('年', '-').replace('月', '-').replace('日', '').split('-')[-2:]
    date_suffix = ''.join(f'{int(x):02d}' for x in date_suffix)
    if p['carbonate']:
        dc_name = f'碳酸钠-化学有害因素检测结果数据转换记录表-{date_suffix}.docx'
    else:
        dc_name = f'氢氧化钠-化学有害因素检测结果数据转换记录表-{date_suffix}.docx'
    dc_out = os.path.join(outdir, dc_name)
    shutil.copy(DC_TPL, dc_out)
    d = Document(dc_out)
    body = d.element.body
    tbls = body.findall(qn('w:tbl'))
    assert len(tbls) == 2
    # 删除第二个表及其后的空段，只保留第一个表和 sectPr
    for child in list(body):
        if child.tag == qn('w:sectPr'):
            continue
        if child is tbls[0]:
            continue
        body.remove(child)

    t = d.tables[0]
    # 表头
    r0 = t.rows[0]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r0[0], t.rows[0]), f'项目编号：{p["proj"]}')
    r1 = t.rows[1]._tr.findall(qn('w:tc'))
    cell_set(_Cell(r1[1], t.rows[1]), p['company'])
    cell_set(_Cell(r1[3], t.rows[1]), p['item'])
    # 限值
    r3 = t.rows[3]._tr.findall(qn('w:tc'))
    if p['carbonate']:
        cell_set(_Cell(r3[2], t.rows[3]), '3 mg/m3')
        cell_set(_Cell(r3[4], t.rows[3]), '6 mg/m3')
        cell_set(_Cell(r3[6], t.rows[3]), '——  mg/m3')
        # 碳酸钠适用 PC-TWA / PC-STEL：勾选 CSTE，不勾 CME（与 2025 碳酸钠模板一致）
        hdr_tc = t.rows[5]._tr.findall(qn('w:tc'))[-1]
        syms = list(hdr_tc.iter(qn('w:sym')))
        assert len(syms) == 3, len(syms)
        for sym, ch in zip(syms, ('00FE', '00A8', '00A8')):
            sym.set(qn('w:char'), ch)
    else:
        cell_set(_Cell(r3[2], t.rows[3]), '——  mg/m3')
        cell_set(_Cell(r3[4], t.rows[3]), '——   mg/m3')
        cell_set(_Cell(r3[6], t.rows[3]), '2 mg/m3')

    rows_def = p['rows031']
    n = len(rows_def)
    # 分组：连续同一岗位
    groups = []
    for i, row in enumerate(rows_def):
        key = (row[1], row[2])
        if groups and groups[-1][0] == key:
            groups[-1][1].append(i)
        else:
            groups.append((key, [i]))
    group_of = {}
    for g in groups:
        for idx in g[1]:
            group_of[idx] = g

    for i in range(12):
        row = t.rows[7 + i]
        tcs = row._tr.findall(qn('w:tc'))
        assert len(tcs) == 11
        for tc in tcs:
            clear_vmerge(tc)
        if i >= n:
            for tc in tcs:
                c = _Cell(tc, row)
                cell_set(c, '')
                style_center(c)
            continue
        no, dept, post, point, single, rep = rows_def[i]
        v0, loq = p['calc'][no]
        res = f'＜{loq:.2f}'
        key, idxs = group_of[i]
        first = (i == idxs[0])
        c = [_Cell(tcs[j], row) for j in range(11)]
        cell_set(c[0], no)
        if first:
            cell_set_lines(c[1], [dept, post])
            for pp in c[1].paragraphs:
                tighten(pp)
        else:
            cell_set(c[1], '')
        cell_set(c[2], point)
        cell_set(c[3], single)
        cell_set(c[4], rep)
        if first:
            cell_set(c[5], '—')
            cell_set(c[6], '—')
            cell_set(c[7], '—')
        else:
            cell_set(c[5], '')
            cell_set(c[6], '')
            cell_set(c[7], '')
        cell_set(c[8], res)
        if first:
            cell_set(c[9], '—')
            cell_set(c[10], res)
        else:
            cell_set(c[9], '')
            cell_set(c[10], '')
        for cc in c:
            style_center(cc)
        # 合并列
        if len(idxs) > 1:
            for j in (1, 5, 6, 7, 9, 10):
                if first:
                    add_vmerge(tcs[j], True)
                else:
                    add_vmerge(tcs[j], False)

    # 表后补一个 1pt 空的收尾段落，避免 Word 自动补段把空页挤到第 2 页
    sectPr = d.element.body.find(qn('w:sectPr'))
    tail = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:before'), '0')
    sp.set(qn('w:after'), '0')
    sp.set(qn('w:line'), '20')
    sp.set(qn('w:lineRule'), 'exact')
    pPr.append(sp)
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '2')
    rPr.append(sz)
    pPr.append(rPr)
    tail.append(pPr)
    sectPr.addprevious(tail)

    d.save(dc_out)
    return dc_out


# ---------------- 执行 ----------------
for p in PROJECTS:
    p['dir'] = p.get('dir') or p['company']

if __name__ == '__main__':
    aa_only = '--aa-only' in sys.argv
    for p in PROJECTS:
        aa, dc = build_020(p)
        print('  AA ->', aa)
        if not aa_only:
            print('  DC ->', build_031(p))
