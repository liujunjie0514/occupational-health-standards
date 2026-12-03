# -*- coding: utf-8 -*-
"""检查每页页首是否具备「单号 + 部门标题 + 列名」三要素。"""
import re
import sys
import pymupdf as fitz

PDF = r'D:/桌面/评价项目/2026/中国电子科技集团公司第四十六研究所/评价报告/中国电子科技集团公司第四十六研究所（津南所区）检测结果报告单.pdf'
HDR = 'BHLWS-XP-2026-43'


def norm(s):
    return re.sub(r'\s+', '', s or '')


def lines_of(pg):
    out = []
    for blk in pg.get_text('dict')['blocks']:
        if blk.get('type') != 0:
            continue
        for ln in blk['lines']:
            txt = ''.join(sp['text'] for sp in ln['spans'])
            if txt.strip() and HDR not in norm(txt)[:200]:
                out.append((round(ln['bbox'][1], 1), round(ln['bbox'][0], 1), txt))
    return sorted(out)


d = fitz.open(PDF)
bad = []
for i, pg in enumerate(d):
    ls = [l for l in lines_of(pg) if l[0] > 40]
    if not ls:
        continue
    # 只看页首 200pt 内的行
    top = [l for l in ls if l[0] < 250]
    txt = ' '.join(norm(l[2]) for l in top)
    if i < 3:            # 封面/声明/目录
        continue
    has_no = bool(re.search(r'报告单[（(]\d{1,2}[)）]', txt))
    is_fields = ('用人单位' in txt and '检测类别' in txt)
    has_col = ('样品编号' in txt) or ('测量序号' in txt) or ('测量区域' in txt) or ('岗位/工种' in txt)
    ok = has_no and (is_fields or has_col)
    if not ok:
        bad.append((i + 1, has_no, int(is_fields), has_col, txt[:70]))
print('页数', d.page_count, '不合格页', len(bad))
for b in bad:
    print('  p%-3d no=%d fields=%d col=%d | %s' % b)
