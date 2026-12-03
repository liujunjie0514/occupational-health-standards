# -*- coding: utf-8 -*-
"""给多页式大表的每一行加 <w:cantSplit/>，禁止单行跨页。

行被拆到两页会让下一页顶部出现半行（岗位列尾巴 + 编号），
既破坏「每页有表头」的判定，也影响观感。

用法：python no_split_rows.py <docx>
"""
import os
import sys

import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

_here = os.path.dirname(os.path.abspath(__file__))
if _here not in sys.path:
    sys.path.insert(0, _here)


def main(path):
    d = docx.Document(path)
    n = 0
    for tbl in d.element.body.findall(qn('w:tbl')):
        trs = tbl.findall(qn('w:tr'))
        if len(trs) <= 10:
            continue
        for tr in trs:
            trPr = tr.find(qn('w:trPr'))
            if trPr is None:
                trPr = OxmlElement('w:trPr')
                tr.insert(0, trPr)
            if trPr.find(qn('w:cantSplit')) is None:
                el = OxmlElement('w:cantSplit')
                th = trPr.find(qn('w:trHeight'))
                if th is not None:
                    th.addprevious(el)   # schema 顺序：cantSplit 在 trHeight 之前
                else:
                    trPr.append(el)
                n += 1
    d.save(path)
    print('已加 cantSplit %d 行' % n)


if __name__ == '__main__':
    main(sys.argv[1])
