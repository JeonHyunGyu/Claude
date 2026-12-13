import copy, sys
from pptx import Presentation
from pptx.util import Inches
from lxml import etree
A="http://schemas.openxmlformats.org/drawingml/2006/main"
def q(t): return "{%s}%s"%(A,t)

src, dst = sys.argv[1], sys.argv[2]
p=Presentation(src)
gf=[s for s in p.slides[7].shapes if s.has_table][0]
tb=gf.table

# 'RQ1 · 예측 모형' 행 삭제 (RQ1 두 행을 하나로 합침)
tbl=tb._tbl
trs=tbl.findall(q("tr"))
tbl.remove(trs[2])

def set_cell(cell, paras):
    """paras: [[(텍스트, 굵게, 색상 schemeClr 또는 None), ...], ...]"""
    txBody=cell._tc.find(q("txBody"))
    old=txBody.findall(q("p"))
    tmpl=old[0]
    for o in old: txBody.remove(o)
    for runs in paras:
        pe=etree.SubElement(txBody,q("p"))
        pe.append(copy.deepcopy(tmpl.find(q("pPr"))))
        for text,bold,color in runs:
            r=etree.SubElement(pe,q("r"))
            rp=etree.SubElement(r,q("rPr"),lang="ko-KR",altLang="en-US",sz="1800",dirty="0")
            if bold: rp.set("b","1")
            if color:
                sf=etree.SubElement(rp,q("solidFill")); etree.SubElement(sf,q("schemeClr"),val=color)
            etree.SubElement(r,q("t")).text=text
        etree.SubElement(pe,q("endParaRPr"),lang="ko-KR",altLang="en-US",sz="1800",dirty="0")

# 머리행
set_cell(tb.cell(0,0),[[("연구 질문",True,"bg1")]])
set_cell(tb.cell(0,1),[[("결과",True,"bg1")]])
set_cell(tb.cell(0,2),[[("활용",True,"bg1")]])
# RQ1
set_cell(tb.cell(1,0),[[("RQ1. ",True,"tx1"),("비가 오면 평균속도가 시간대·구간별로 다르게 떨어지는가",False,"tx1")]])
set_cell(tb.cell(1,1),[[("다르게 떨어짐",True,"tx1")],
                       [("(혼잡 해소 시간대 감소 폭 최대, 일부 시간대에서 구간 차이)",False,"tx1")]])
set_cell(tb.cell(1,2),[[("교통정보·관리를 집중할 시간대·구간 판단",True,"accent1")],
                       [("예측 모형에 시간대·구간별로 반영할 근거",True,"accent1")]])
# RQ2
set_cell(tb.cell(2,0),[[("RQ2. ",True,"tx1"),("비가 오면 날짜 간 속도 변동성도 커지는가",False,"tx1")]])
set_cell(tb.cell(2,1),[[("증가 경향, ",False,"tx1"),("통계적으로 미확인",True,"tx1")]])
set_cell(tb.cell(2,2),[[("예측 범위를 넓힐 근거 부족",True,"accent6")],
                       [("강우일을 늘려 검증 필요",True,"accent6")]])

# 열 너비·행 높이 (표 전체 크기는 유지)
for c,w in zip(tb.columns,(5.6,5.6,6.34)): c.width=Inches(w)
for r,h in zip(tb.rows,(0.65,1.55,1.55)): r.height=Inches(h)
p.save(dst)
