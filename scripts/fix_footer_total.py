# -*- coding: utf-8 -*-
"""页脚静态总页数同步：把「共 N 页」的 N 改成实际印刷页数。

用法：python fix_footer_total.py <docx> <新总数>
"""
import sys
import docx
from docx.oxml.ns import qn

path = sys.argv[1]
new = sys.argv[2]
d = docx.Document(path)
n = 0
for s in d.sections:
    for tag in ('footer', 'even_page_footer', 'first_page_footer'):
        f = getattr(s, tag, None)
        if f is None:
            continue
        ts = [t for t in f._element.iter(qn('w:t'))]
        for i, t in enumerate(ts):
            if (t.text or '').strip() == '共' and i + 1 < len(ts):
                nxt = ts[i + 1]
                old = nxt.text
                if old and old.strip().isdigit() and old != new:
                    nxt.text = new
                    n += 1
                    print('%s: %s -> %s' % (tag, old, new))
print('共改 %d 处' % n)
if n:
    d.save(path)
    print('已写入')
