# -*- coding: utf-8 -*-
"""学河西做法：用 Word 表格「重复标题行」(w:tblHeader) 代替手动插续表头块。
每个大表只保留一个单号+标题+列名块，把这三行设为 tblHeader，
Word 换页时自动重复，前页自然填满，不会因手动插块+段前分页留大片空白。

同时：
- 清除所有 pageBreakBefore（含字段表→结果表之间），全文连续流；
- 数据行去掉 keepNext（允许自然断行）。
"""
import re
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.path.insert(0, 'D:/桌面/评价项目/2026/中国电子科技集团公司第四十六研究所/评价报告/_tmp')
import flow_clean as F


def set_tblheader(tr, on=True):
    trPr = tr.find(qn('w:trPr'))
    if trPr is None:
        trPr = OxmlElement('w:trPr')
        tr.insert(0, trPr)
    e = trPr.find(qn('w:tblHeader'))
    if on and e is None:
        trPr.append(OxmlElement('w:tblHeader'))
    elif not on and e is not None:
        trPr.remove(e)


def main(path):
    doc = Document(path)
    stats = {'pb_off': 0, 'kn_off': 0, 'hdr': 0, 'empty_p_pb': 0}

    # 全文清除分页 + 数据行去 keepNext
    for tbl in doc.element.body.findall(qn('w:tbl')):
        trs = tbl.findall(qn('w:tr'))
        for tr in trs:
            F.set_pb(tr, False)
            stats['pb_off'] += 1
            s = F.norm(tr)
            k = F.kind(s)
            if k in ('name', 'title', 'col'):
                F.set_kn(tr, True)
            else:
                F.set_kn(tr, False)
                stats['kn_off'] += 1

    # 每个大表：把首个 name/title/col 连续块设为重复标题行
    for tbl in doc.element.body.findall(qn('w:tbl')):
        trs = tbl.findall(qn('w:tr'))
        if len(trs) <= 10:
            continue
        ks = [F.kind(F.norm(t)) for t in trs]
        if 'name' not in ks:
            continue
        i = ks.index('name')
        # 从 name 起，name→title→col 连续三行
        seq = []
        if i < len(ks) and ks[i] == 'name':
            seq.append(i)
        if i + 1 < len(ks) and ks[i + 1] == 'title':
            seq.append(i + 1)
        if i + 2 < len(ks) and ks[i + 2] == 'col':
            seq.append(i + 2)
        for j in seq:
            set_tblheader(trs[j], True)
            stats['hdr'] += 1

    # 空段落上的段前分页也清掉
    for el in doc.element.body.iterchildren():
        if el.tag != qn('w:p') or F.norm(el):
            continue
        pPr = el.find(qn('w:pPr'))
        if pPr is None:
            continue
        e = pPr.find(qn('w:pageBreakBefore'))
        if e is not None:
            pPr.remove(e)
            stats['empty_p_pb'] += 1

    doc.save(path)
    print(stats)


if __name__ == '__main__':
    main(sys.argv[1])
