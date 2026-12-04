# 报告单表头规格校正：
#  1) "检 测 结 果 报 告 单（N）"标题行 → 字体2号(sz=44)、单倍行距(line=240 auto)
#  2) 列名行(样品编号/测量序号/检测序号) → 行距固定12磅(line=240 exact)、行高1cm(trHeight=567 atLeast)
import sys,re
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
path=sys.argv[1]
doc=Document(path)

def set_spacing(p, line, rule):
    pPr=p.find(qn('w:pPr'))
    if pPr is None:
        pPr=OxmlElement('w:pPr'); p.insert(0,pPr)
    sp=pPr.find(qn('w:spacing'))
    if sp is None:
        sp=OxmlElement('w:spacing'); pPr.append(sp)
    sp.set(qn('w:line'),str(line)); sp.set(qn('w:lineRule'),rule)

def set_run_sz(r, sz):
    rPr=r.find(qn('w:rPr'))
    if rPr is None:
        rPr=OxmlElement('w:rPr'); r.insert(0,rPr)
    for tag in ('w:sz','w:szCs'):
        e=rPr.find(qn(tag))
        if e is None:
            e=OxmlElement(tag); rPr.append(e)
        e.set(qn('w:val'),str(sz))

title_hit=0; col_hit=0
for tbl in doc.element.body.iter(qn('w:tbl')):
    for tr in tbl.findall(qn('w:tr')):
        tr_txt="".join(x.text or "" for x in tr.iter(qn('w:t')))
        pPr=tr.find(qn('w:trPr')); th=0
        if pPr is not None:
            he=pPr.find(qn('w:trHeight'))
            if he is not None: th=int(he.get(qn('w:val')) or 0)
        # --- 列名行识别：表头列名 + 行高<1000(排除内嵌大单元格) ---
        is_col = (th<1000) and ('样品编号' in tr_txt or '测量序号' in tr_txt or '检测序号' in tr_txt) and ('岗位' in tr_txt or '测量区域' in tr_txt or '检测位置' in tr_txt)
        if is_col:
            if pPr is None:
                pPr=OxmlElement('w:trPr'); tr.insert(0,pPr)
            he=pPr.find(qn('w:trHeight'))
            if he is None:
                he=OxmlElement('w:trHeight'); pPr.append(he)
            he.set(qn('w:val'),'567'); he.set(qn('w:hRule'),'atLeast')
            for tc in tr.findall(qn('w:tc')):
                for p in tc.findall(qn('w:p')):
                    set_spacing(p,240,'exact')
            col_hit+=1
        # --- 标题行识别 ---
        for tc in tr.findall(qn('w:tc')):
            for p in tc.findall(qn('w:p')):
                t="".join(x.text or "" for x in p.iter(qn('w:t')))
                if re.search(r'检\s*测\s*结\s*果\s*报\s*告\s*单\s*[（(]\s*\d+\s*[）)]',t):
                    for r in p.findall(qn('w:r')):
                        set_run_sz(r,44)
                    set_spacing(p,240,'auto')
                    title_hit+=1
doc.save(path)
print(f"标题行处理 {title_hit} 处；列名行处理 {col_hit} 处")
