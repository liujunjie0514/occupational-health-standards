# 部门标题行（XX工作场所空气中YY浓度检测结果（M月D日）（续)）：
#   行距固定16磅(line=320 exact)、行高1.2cm(trHeight=680 atLeast)
import sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
path=sys.argv[1]
doc=Document(path)
def set_spacing(p,line,rule):
    pPr=p.find(qn('w:pPr'))
    if pPr is None: pPr=OxmlElement('w:pPr'); p.insert(0,pPr)
    sp=pPr.find(qn('w:spacing'))
    if sp is None: sp=OxmlElement('w:spacing'); pPr.append(sp)
    sp.set(qn('w:line'),str(line)); sp.set(qn('w:lineRule'),rule)
hit=0
for tbl in doc.element.body.iter(qn('w:tbl')):
    for tr in tbl.findall(qn('w:tr')):
        t="".join(x.text or "" for x in tr.iter(qn('w:t')))
        if not ('浓度检测结果' in t or '强度测量结果' in t or '测量结果' in t): continue
        if not ('工作场所' in t or '空气中' in t): continue
        if len(t)>90: continue
        pPr=tr.find(qn('w:trPr'))
        if pPr is None: pPr=OxmlElement('w:trPr'); tr.insert(0,pPr)
        he=pPr.find(qn('w:trHeight'))
        if he is None: he=OxmlElement('w:trHeight'); pPr.append(he)
        he.set(qn('w:val'),'680'); he.set(qn('w:hRule'),'atLeast')
        for tc in tr.findall(qn('w:tc')):
            for p in tc.findall(qn('w:p')):
                set_spacing(p,320,'exact')
        hit+=1
doc.save(path)
print("部门标题行处理",hit,"处")
