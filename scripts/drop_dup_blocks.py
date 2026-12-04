# -*- coding: utf-8 -*-
"""删除「后面没有数据行」的冗余表头块（单号 + 部门标题 + 列名 三行）。

补表头是逐页插入的，偶尔会在同一个块首插入两份表头：
    [单号][部门][列名] [单号][部门（续）][列名] [数据...]
前一份就是冗余块，它单独占掉一页（页上只有表头，没数据）。

判定：一个表头三行块，若紧跟其后的不是数据行（而是另一个表头块），则整块删除。

用法：python drop_dup_blocks.py <docx> [--dry]
"""
import re
import sys

import docx
from docx.oxml.ns import qn

NO_RE = re.compile(r'^检测结果报告单（\d+）$')
COL_KEY = '样品编号'


def row_text(tr):
    return re.sub(r'\s+', '', ''.join(t.text or '' for t in tr.iter(qn('w:t'))))


def kind(tr):
    t = row_text(tr)
    if NO_RE.match(t):
        return 'no'
    if COL_KEY in t and '采样时段' in t:
        return 'col'
    if len(t) >= 12 and ('检测结果' in t or '测量结果' in t):
        return 'dept'
    return 'data' if t else 'blank'


def main(path, dry=False):
    d = docx.Document(path)
    removed = 0
    detail = []
    for tbl in d.element.body.findall(qn('w:tbl')):
        changed = True
        while changed:
            changed = False
            trs = tbl.findall(qn('w:tr'))
            ks = [kind(t) for t in trs]
            for i in range(len(trs) - 2):
                if ks[i] == 'no' and ks[i + 1] == 'dept' and ks[i + 2] == 'col':
                    nxt = ks[i + 3] if i + 3 < len(ks) else 'data'
                    if nxt in ('no', 'dept', 'col', 'blank'):
                        detail.append(row_text(trs[i]))
                        if not dry:
                            for t in trs[i:i + 3]:
                                tbl.remove(t)
                        removed += 1
                        changed = not dry
                        break
    print("冗余表头块 %d 处" % removed)
    for x in detail[:10]:
        print("   ", x)
    if not dry and removed:
        d.save(path)
        print("已保存", path)


if __name__ == '__main__':
    p = [a for a in sys.argv[1:] if not a.startswith('--')][0]
    main(p, '--dry' in sys.argv)
