# -*- coding: utf-8 -*-
"""检查每页页脚「第N页/共M页」的连续性与总页数。"""
import sys, re
import pymupdf as fitz

path = sys.argv[1]
d = fitz.open(path)
bad, nos, totals = [], [], set()
for i, p in enumerate(d, 1):
    flat = re.sub(r'\s+', '', p.get_text('text'))
    m = re.search(r'第(\d{1,3})页/共(\d{1,3})(?!\d)', flat)
    if not m:
        bad.append((i, '无页脚'))
        continue
    n, tot = int(m.group(1)), int(m.group(2))
    nos.append((i, n))
    totals.add(tot)
    if n != i:
        bad.append((i, '第%d页' % n))
print('物理页 %d，页脚总页数取值 %s' % (d.page_count, sorted(totals)))
print('页码与物理页不一致 %d 处' % len(bad))
for x in bad[:12]:
    print('   p%d -> %s' % x)
