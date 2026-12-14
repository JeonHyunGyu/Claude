# 6페이지 'RQ1에 대한 답' 칸을 '구간별 강우 효과' 점그래프로 교체 (다른 부분은 그대로)
import copy, sys
import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.dml.color import RGBColor

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
def q(t): return "{%s}%s" % (A, t)

src, csv, dst = sys.argv[1:4]
p = Presentation(src)
s = p.slides[5]
shapes = {sh.shape_id: sh for sh in s.shapes}

# 1) 머리글 글자만 바꾸기 (■ 서식 유지)
hdr = shapes[30]
para = hdr.text_frame.paragraphs[0]
runs = para.runs
runs[1].text = "구간별 강우 효과"
for r in runs[2:]:
    r._r.getparent().remove(r._r)
extra = copy.deepcopy(runs[1]._r)
para._p.append(extra)
rp = extra.find(q("rPr")); rp.set("sz", "1300"); rp.set("b", "0")
rp.find(q("solidFill")).find(q("srgbClr")).set("val", "595959")
extra.find(q("t")).text = "  (점 1개 = 구간 1개, km/h)"

# 2) 기존 답 글상자 삭제
box = shapes[32]._element
box.getparent().remove(box)

# 3) 점그래프 (구간 간 차이가 확인된 3개 시간대)
df = pd.read_csv(csv)
periods = ["심야·새벽", "오전 첨두", "주간 비첨두"]
b = df[(df["모형"] == "B") & (df["시간대"].isin(periods))]
links = list(dict.fromkeys(b["링크아이디"]))
cd = CategoryChartData()
cd.categories = periods
for lk in links:
    sub = b[b["링크아이디"] == lk].set_index("시간대")
    cd.add_series(sub["구간"].iloc[0], [round(float(sub.loc[pp, "계수"]), 3) for pp in periods])

gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(12.55), Inches(8.3),
                        Inches(6.3), Inches(2.25), cd)
ch = gf.chart
ch.has_legend = False
ch.font.size = Pt(12)
for ser in ch.plots[0].series:
    ser.smooth = False
    ser.format.line.fill.background()
    m = ser.marker
    m.style = XL_MARKER_STYLE.CIRCLE; m.size = 8
    m.format.fill.solid(); m.format.fill.fore_color.rgb = RGBColor(0x01, 0x41, 0x95)
    m.format.line.fill.background()
    # 겹치는 점이 보이도록 반투명
    clr = m.format.fill._xPr.find(".//" + q("srgbClr"))
    etree.SubElement(clr, q("alpha"), val="55000")

va = ch.value_axis
va.minimum_scale, va.maximum_scale, va.major_unit = -1.5, 0.5, 0.5
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = RGBColor(0xD9, 0xD9, 0xD9)
va.major_gridlines.format.line.width = Pt(0.75)
va.tick_labels.number_format = "0.0"; va.tick_labels.number_format_is_linked = False
va.tick_labels.font.size = Pt(12); va.tick_labels.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
va.format.line.fill.background()

ca = ch.category_axis
ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
ca.tick_labels.font.size = Pt(14); ca.tick_labels.font.color.rgb = RGBColor(0x11, 0x11, 0x11)
ca.format.line.color.rgb = RGBColor(0x77, 0x77, 0x77); ca.format.line.width = Pt(1)

p.save(dst)
