# -*- coding: utf-8 -*-
"""
add_supplement_v6.py
기말 보고서용: 기존 발표 자료(기말발표_전현규_1.pptx)에 발표 이후 보완 분석(15~17번)을 추가한다.

  - 7번 슬라이드 뒤에 'Part 4 보완 분석' 3장 추가
      (8) 강우 영향의 실무적 크기       ← 15번 1부
      (9) 평소 혼잡 수준과 강우 영향     ← 15번 2부
      (10) 강우 반영 예측 성능과 연도별 안정성 ← 16·17번
  - 결론 슬라이드: Part 5로 바꾸고 결과·활용·한계·향후 과제 수정
  - 맨 뒤에 부록 1장 추가 (16번 시간대별 MAE, 미리 정한 비교, 17번 연도별 계수)
  - 다른 슬라이드는 건드리지 않음 (쪽 번호만 갱신)

사용법: python add_supplement_v6.py 입력.pptx 출력.pptx CSV폴더
숫자는 모두 사용자가 실행한 15~17번 출력값/CSV에서 가져온다.
"""
import copy
import sys
import zipfile
from pathlib import Path

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_MARKER_STYLE
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

SRC, OUT, CSV = sys.argv[1], sys.argv[2], Path(sys.argv[3])
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
BLUE, MID, LIGHT, GRAY, DGRAY = "014195", "6E8FC9", "A9BEE3", "B8BEC8", "8C939E"
PERIODS = ["심야·새벽", "오전 첨두", "주간 비첨두", "오후 첨두", "혼잡 해소", "야간 비첨두"]
MINUS = "\u2212"


def num(v, d=2, sign=True):
    s = f"{v:+.{d}f}" if sign else f"{v:.{d}f}"
    return s.replace("-", MINUS)


prs = Presentation(SRC)
slides = list(prs.slides)
src7, concl = slides[6], slides[7]
layout = src7.slide_layout
T = {sh.shape_id: sh._element for sh in src7.shapes}


# ------------------------------------------------------------
# 공통 도우미
# ------------------------------------------------------------
def next_id(slide):
    return max(int(e.get("id")) for e in slide.shapes._spTree.iter(qn("p:cNvPr"))) + 1


def add_el(slide, el):
    el = copy.deepcopy(el)
    slide.shapes._spTree.append(el)
    el.find(".//" + qn("p:cNvPr")).set("id", str(next_id(slide)))
    return el


def set_xfrm(el, x, y, w, h):
    xf = el.find(".//" + qn("a:xfrm"))
    if xf is None:
        xf = el.find(qn("p:xfrm"))
    xf.find(qn("a:off")).set("x", str(int(Inches(x))))
    xf.find(qn("a:off")).set("y", str(int(Inches(y))))
    xf.find(qn("a:ext")).set("cx", str(int(Inches(w))))
    xf.find(qn("a:ext")).set("cy", str(int(Inches(h))))


def set_first_text(el, text):
    """첫 문단의 첫 run에 text를 넣고 나머지 run은 지운다."""
    p = el.find(".//" + qn("a:p"))
    runs = p.findall(qn("a:r"))
    runs[0].find(qn("a:t")).text = text
    for r in runs[1:]:
        p.remove(r)


def run(text, sz=1600, bold=False, color="111111"):
    r = etree.SubElement(etree.Element(qn("a:p")), qn("a:r"))
    rpr = etree.SubElement(r, qn("a:rPr"), lang="ko-KR", altLang="en-US", sz=str(sz),
                           b="1" if bold else "0", dirty="0")
    sf = etree.SubElement(rpr, qn("a:solidFill"))
    etree.SubElement(sf, qn("a:srgbClr"), val=color)
    etree.SubElement(r, qn("a:t")).text = text
    return r


def new_slide(part, title):
    s = prs.slides.add_slide(layout)
    for sh in list(s.shapes):
        sh._element.getparent().remove(sh._element)
    for key, txt in [(2, part), (3, title), (25, None)]:
        el = add_el(s, T[key])
        if txt:
            set_first_text(el, txt)
    return s


def header(slide, x, y, w, text):
    el = add_el(slide, T[27])
    set_xfrm(el, x, y, w, 0.45)
    el.findall(".//" + qn("a:r"))[1].find(qn("a:t")).text = text
    ln = add_el(slide, T[28])
    set_xfrm(ln, x, y + 0.52, w, 0)


def bullets(slide, x, y, w, h, items, sz=1600):
    """items: [문자열 | [(text, bold, color), ...] | ("-", 문자열)] (하위 항목은 '-')."""
    el = add_el(slide, T[32])
    set_xfrm(el, x, y, w, h)
    tx = el.find(".//" + qn("p:txBody"))
    tpl_p = tx.find(qn("a:p"))
    tpl_ppr = tpl_p.find(qn("a:pPr"))
    for p in tx.findall(qn("a:p")):
        tx.remove(p)
    for it in items:
        p = etree.SubElement(tx, qn("a:p"))
        ppr = copy.deepcopy(tpl_ppr)
        p.append(ppr)
        if isinstance(it, tuple) and it[0] == "-":
            ppr.set("marL", "457200")
            ppr.find(qn("a:buChar")).set("char", "-")
            ppr.find(qn("a:spcBef")).find(qn("a:spcPts")).set("val", "300")
            it = it[1]
        segs = [(it, False, "111111")] if isinstance(it, str) else it
        for t, b, c in segs:
            p.append(run(t, sz, b, c))
    return el


def note(slide, x, y, w, lines, sz=1000):
    el = add_el(slide, T[26])
    set_xfrm(el, x, y, w, 0.35)
    tx = el.find(".//" + qn("p:txBody"))
    for p in tx.findall(qn("a:p")):
        tx.remove(p)
    for i, ln in enumerate(lines):
        p = etree.SubElement(tx, qn("a:p"))
        ppr = etree.SubElement(p, qn("a:pPr"), marL="0", indent="0")
        if i:
            etree.SubElement(etree.SubElement(ppr, qn("a:spcBef")), qn("a:spcPts"), val="100")
        etree.SubElement(ppr, qn("a:buNone"))
        p.append(run(ln, sz, False, "595959"))


def frame(slide, x, y, w, h):
    el = add_el(slide, T[4])
    set_xfrm(el, x, y, w, h)


def table(slide, x, y, widths, rows, row_h=0.42, sz=1500, align=None, emph=()):
    """rows[0]은 머리행. emph: 강조할 (행, 열) 또는 행 번호."""
    el = add_el(slide, T[29])
    set_xfrm(el, x, y, sum(widths), row_h * len(rows))
    tbl = el.find(".//" + qn("a:tbl"))
    trs = tbl.findall(qn("a:tr"))
    head_tc = copy.deepcopy(trs[0].findall(qn("a:tc"))[0])
    body_tc = copy.deepcopy(trs[1].findall(qn("a:tc"))[0])
    grid = tbl.find(qn("a:tblGrid"))
    for g in grid.findall(qn("a:gridCol")):
        grid.remove(g)
    for tr in trs:
        tbl.remove(tr)
    for w in widths:
        etree.SubElement(grid, qn("a:gridCol"), w=str(int(Inches(w))))
    align = align or ["l"] + ["ctr"] * (len(widths) - 1)
    for ri, row in enumerate(rows):
        tr = etree.SubElement(tbl, qn("a:tr"), h=str(int(Inches(row_h))))
        for ci, val in enumerate(row):
            tc = copy.deepcopy(head_tc if ri == 0 else body_tc)
            tx = tc.find(qn("a:txBody"))
            for p in tx.findall(qn("a:p")):
                tx.remove(p)
            hot = ri in emph or (ri, ci) in emph
            for line in str(val).split("\n"):
                p = etree.SubElement(tx, qn("a:p"))
                if align[ci] != "l":
                    etree.SubElement(p, qn("a:pPr"), algn=align[ci])
                if ri == 0:
                    p.append(run(line, sz, True, "FFFFFF"))
                else:
                    p.append(run(line, sz, hot or ci == 0, BLUE if hot else "111111"))
            tr.append(tc)
    return el


# ------------------------------------------------------------
# 차트 도우미 (기존 6·7쪽 차트와 같은 글자 크기·색)
# ------------------------------------------------------------
def rgb(h):
    return RGBColor.from_string(h)


def style_chart(ch, title, legend=True):
    ch.font.size = Pt(15)
    ch.font.color.rgb = rgb("555555")
    ch.has_title = True
    tf = ch.chart_title.text_frame
    tf.text = title
    f = tf.paragraphs[0].runs[0].font
    f.size, f.bold, f.color.rgb = Pt(19), True, rgb("111111")
    if legend:
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(15)
        ch.legend.font.color.rgb = rgb("111111")
    else:
        ch.has_legend = False


def style_axes(ch, vmin, vmax, unit, fmt="0.0", cat_title=None, val_title=None):
    va = ch.value_axis
    va.minimum_scale, va.maximum_scale, va.major_unit = vmin, vmax, unit
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("D9D9D9")
    va.major_gridlines.format.line.width = Pt(0.75)
    va.format.line.fill.background()
    va.tick_labels.number_format, va.tick_labels.number_format_is_linked = fmt, False
    va.tick_labels.font.size = Pt(15)
    ca = ch.category_axis
    ca.format.line.color.rgb = rgb("777777")
    ca.tick_labels.font.size = Pt(16)
    ca.tick_labels.font.color.rgb = rgb("111111")
    for ax, t in [(ca, cat_title), (va, val_title)]:
        if t:
            ax.has_title = True
            ax.axis_title.text_frame.text = t
            af = ax.axis_title.text_frame.paragraphs[0].runs[0].font
            af.size, af.bold, af.color.rgb = Pt(14), False, rgb("555555")


def low_labels(ax):
    """축 눈금 글자를 그림 아래쪽에 둔다 (음수 막대가 있어도 글자가 겹치지 않게)."""
    tl = ax._element.find(qn("c:tickLblPos"))
    tl.set("val", "low")


def err_bars(ser, half):
    """막대 계열에 대칭 오차막대(사용자 지정 값)를 넣는다."""
    xml = ('<c:errBars xmlns:c="%s" xmlns:a="%s"><c:errBarType val="both"/><c:errValType val="cust"/>'
           '<c:noEndCap val="0"/>' % (NS["c"], NS["a"]))
    for tag in ["plus", "minus"]:
        pts = "".join(f'<c:pt idx="{i}"><c:v>{v:.4f}</c:v></c:pt>' for i, v in enumerate(half))
        xml += (f'<c:{tag}><c:numLit><c:formatCode>General</c:formatCode>'
                f'<c:ptCount val="{len(half)}"/>{pts}</c:numLit></c:{tag}>')
    xml += ('<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:ln>'
            '</c:spPr></c:errBars>')
    el = etree.fromstring(xml)
    ser._element.find(qn("c:cat")).addprevious(el)


# ------------------------------------------------------------
# 자료
# ------------------------------------------------------------
size = pd.read_csv(CSV / "혼잡수준_시간대별_실무크기.csv", encoding="utf-8-sig").set_index("시간대")
tt = pd.read_csv(CSV / "혼잡수준_시간대별_통행시간.csv", encoding="utf-8-sig")
pts = pd.read_csv(CSV / "혼잡수준_링크시간대_60개.csv", encoding="utf-8-sig")
met = pd.read_csv(CSV / "예측비교_2026검증_지표.csv", encoding="utf-8-sig")
mae_p = pd.read_csv(CSV / "예측비교_2026검증_시간대별.csv", encoding="utf-8-sig").set_index("시간대")
yr = pd.read_csv(CSV / "연도별_강우효과_계수.csv", encoding="utf-8-sig")
NS_PERIODS = {"심야·새벽", "야간 비첨두"}   # 평균속도 차이가 유의하지 않은 시간대 (08·14번)

# 15번 2부 상호작용 회귀, 16번 미리 정한 비교, 17번 동일성 검정: 출력값 (사용자 실행 결과)
GAMMA = [("시간대를 섞어 비교", "+0.22km/h", "0.010"),
         ("같은 시간대 안 (주 분석)", MINUS + "0.35km/h", "< 0.001"),
         ("같은 시간대 안, % 기준", "+0.87%p", "0.11")]
DCOMP = [("시간대별 반영 vs 비 미반영", -0.0334, -0.0985, 0.0591),
         ("시간대별 반영 vs 일괄 반영", 0.0212, -0.0150, 0.0700),
         ("구간×시간대별 vs 시간대별", -0.0112, -0.0445, 0.0188),
         ("% 반영 vs km/h 반영 (주 비교)", 0.0210, -0.0084, 0.0508),
         ("개선폭: % 방식 vs km/h 방식", -0.0022, -0.0173, 0.0135)]
YEAR_P = {"심야·새벽": 0.8277, "오전 첨두": 0.5139, "주간 비첨두": 0.1203,
          "오후 첨두": 0.3839, "혼잡 해소": 0.4330, "야간 비첨두": 0.6634}

PART4 = "Part 4  보완 분석"
RX, RW = 12.65, 6.13                     # 오른쪽 글 영역
FOOT_SRC = "자료: 서울시 TOPIS, 기상청 AWS (2024~2026년 6~8월 평일)"

# ============================================================
# (8) 강우 영향의 실무적 크기
# ============================================================
sA = new_slide(PART4, ": 강우 영향의 실무적 크기")
frame(sA, 1.24, 3.30, 11.0, 7.30)
cd = CategoryChartData()
cd.categories = PERIODS
for d in ["상행", "하행"]:
    sub = tt[tt["방향"] == d].set_index("시간대").reindex(PERIODS)
    cd.add_series(d, [round(v, 1) for v in sub["증가_초"]])
gf = sA.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.40), Inches(3.45),
                         Inches(10.7), Inches(6.40), cd)
ch = gf.chart
style_chart(ch, "강우 시 전 구간(약 2.7km) 통행시간 증가 (초)")
style_axes(ch, 0, 90, 15, "0")
plot = ch.plots[0]
plot.gap_width, plot.overlap = 60, -5
for ser, col, ns_col in zip(plot.series, [BLUE, MID], [DGRAY, GRAY]):
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = rgb(col)
    for i, p in enumerate(PERIODS):
        if p in NS_PERIODS:
            pt = ser.points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = rgb(ns_col)
    ser.data_labels.show_value = True
    ser.data_labels.number_format, ser.data_labels.number_format_is_linked = "0", False
    ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    ser.data_labels.font.size = Pt(13)
    ser.data_labels.font.color.rgb = rgb("333333")
note(sA, 1.60, 9.88, 10.40, [
    "주: 시간대별 평균속도 차이(6쪽)를 링크별 비강우 평균속도에 적용해 5개 링크 통행시간을 더한 근사값, "
    "회색은 평균속도 차이가 유의하지 않은 시간대", FOOT_SRC])

header(sA, RX, 3.20, RW, "보완 배경")
bullets(sA, RX, 3.95, RW - 0.18, 1.2, [
    [("기말발표 질의: ", True, BLUE), ("평균속도 감소에서 어떤 의미를 찾을 수 있는가", False, "111111")],
    "강우 영향의 실제 크기, 평소 혼잡과의 관계, 예측 활용 가능성을 추가로 분석"])
header(sA, RX, 5.55, RW, "주요 결과")
oc, sh = size.loc["오후 첨두"], size.loc["혼잡 해소"]
up = tt[tt["방향"] == "상행"].set_index("시간대")
bullets(sA, RX, 6.30, RW - 0.18, 3.5, [
    [("같은 비에도 통행시간 증가는 ", False, "111111"),
     ("밤 2~3초, 오후·저녁 시간대 49~79초", True, BLUE), (" (약 8~11%)", False, "111111")],
    f"평균속도 변화율: 오전 첨두 {num(size.loc['오전 첨두', '비효과_pct'], 1)}%, "
    f"혼잡 해소 {num(sh['비효과_pct'], 1)}%",
    f"오후 첨두는 평소 속도가 가장 낮아({oc['비강우_평균속도']:.1f}km/h) "
    f"통행시간 증가가 가장 큼 (상행 +{up.loc['오후 첨두', '증가_초']:.0f}초)",
    f"강우 영향은 모든 시간대에서 평소 날짜 간 속도 표준편차보다 작음 "
    f"(최대 {size['비효과/평소SD'].max():.2f}배)"])

# ============================================================
# (9) 평소 혼잡 수준과 강우 영향
# ============================================================
sB = new_slide(PART4, ": 평소 혼잡 수준과 강우 영향")
frame(sB, 1.24, 3.30, 11.0, 7.30)
xy = XyChartData()
pcol = {"심야·새벽": GRAY, "야간 비첨두": DGRAY, "오전 첨두": LIGHT,
        "주간 비첨두": MID, "오후 첨두": "2F5DA8", "혼잡 해소": BLUE}
for p in PERIODS:
    s = xy.add_series(p)
    for _, r in pts[pts["시간대"] == p].iterrows():
        s.add_data_point(round(r["비강우_평균속도"], 2), round(r["계수"], 3))
gf = sB.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(1.40), Inches(3.45),
                         Inches(10.7), Inches(6.40), xy)
ch = gf.chart
style_chart(ch, "구간×시간대별 평소 속도와 강우 시 평균속도 차이 (점 60개)")
style_axes(ch, -3.5, 1.0, 0.5, "0.0", "평소(비강우) 평균속도 (km/h)", "강우 시 평균속도 차이 (km/h)")
ch.category_axis.minimum_scale, ch.category_axis.maximum_scale = 5, 35
ch.category_axis.major_unit = 5
ch.category_axis.tick_labels.font.size = Pt(15)
ch.category_axis.tick_labels.font.color.rgb = rgb("555555")
low_labels(ch.category_axis)
for ser, p in zip(ch.plots[0].series, PERIODS):
    ser.format.line.fill.background()
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = 9
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = rgb(pcol[p])
    ser.marker.format.line.fill.background()
note(sB, 1.60, 9.88, 10.40, [
    "주: 점 1개 = 링크×시간대, 강우 시 차이는 링크×시간대별 고정효과 회귀 추정값 (탐색적 그림)",
    FOOT_SRC])

header(sB, RX, 3.20, RW, "확인한 가설 (연구 계기)")
bullets(sB, RX, 3.95, RW - 0.18, 0.7, [
    [("평소 혼잡한(느린) 곳일수록 비가 오면 더 크게 느려지는가", True, "111111")]])
table(sB, RX, 4.80, [2.6, 2.2, 1.33],
      [["비교 방식", "평소 속도 +10km/h", "p (와일드)"]] + [list(g) for g in GAMMA],
      row_h=0.46, sz=1400, emph=(2,))
note(sB, RX, 6.72, RW, [f"+ : 느린(혼잡한) 곳일수록 더 감소,   {MINUS} : 빠른 곳일수록 더 감소 (km/h 기준)"],
     sz=1100)
header(sB, RX, 7.15, RW, "해석")
bullets(sB, RX, 7.85, RW - 0.18, 2.4, [
    [("같은 시간대 안에서는 ", False, "111111"), ("가설과 반대", True, BLUE),
     (": 평소 빠른 구간이 km/h로 더 크게 감소", False, "111111")],
    "% 기준으로는 평소 속도에 따른 차이가 확인되지 않음 → 같은 시간대 안에서는 비슷한 비율로 감소",
    "시간대를 섞을 때의 관계는 시간대(수요) 차이에서 비롯된 것으로 보임"], sz=1500)

# ============================================================
# (10) 강우 반영 예측 성능과 연도별 안정성
# ============================================================
sC = new_slide(PART4, ": 강우 반영 예측 성능과 연도별 안정성")
frame(sC, 1.24, 3.30, 11.0, 7.30)
cd = CategoryChartData()
cd.categories = PERIODS
halves = {}
for y in [2024, 2025, 2026]:
    sub = yr[yr["연도"] == y].set_index("시간대").reindex(PERIODS)
    cd.add_series(f"{y}년", [round(v, 3) for v in sub["계수_kmh"]])
    halves[y] = ((sub["CI상한"] - sub["CI하한"]) / 2).tolist()
gf = sC.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.40), Inches(3.45),
                         Inches(10.7), Inches(6.40), cd)
ch = gf.chart
style_chart(ch, "연도별 강우 시 평균속도 차이 (km/h, 95% 신뢰구간)")
style_axes(ch, -3.5, 1.0, 0.5, "0.0")
low_labels(ch.category_axis)
plot = ch.plots[0]
plot.gap_width, plot.overlap = 55, 0
for ser, col, y in zip(plot.series, [LIGHT, MID, BLUE], [2024, 2025, 2026]):
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = rgb(col)
    ser.invert_if_negative = False
    err_bars(ser, halves[y])
note(sC, 1.60, 9.88, 10.40, [
    "주: 연도별로 따로 추정(링크×시간, 연도×월, 요일 통제), 한 해 한 시간대의 강우일은 7~14일 "
    "(혼잡 해소 7~8일)", FOOT_SRC])

header(sC, RX, 3.20, RW, "예측 성능 비교 (강우 시, 2026년)")
rain = met[met["구분"] == "강우"].set_index("모형")
rows = [["예측 모형", "평균 오차", "편향"]]
for m, lab in [("L0", "비 미반영"), ("L1", "비 효과 1개"), ("L2", "시간대별 6개"), ("L3", "구간×시간대별 60개")]:
    rows.append([lab, f"{rain.loc[m, 'MAE']:.2f}", num(rain.loc[m, "편향"])])
table(sC, RX, 3.90, [2.85, 1.64, 1.64], rows, row_h=0.39, sz=1400, emph=((1, 2),))
note(sC, RX, 5.92, RW, ["2024~25년 학습 → 2026년 예측, 단위 km/h, 편향 = 예측 − 실제"], sz=1100)
header(sC, RX, 6.40, RW, "해석")
bullets(sC, RX, 7.10, RW - 0.18, 3.2, [
    [("비를 반영하지 않으면 강우 시 속도를 ", False, "111111"), ("0.5km/h 과대예측", True, BLUE),
     (" → 반영하면 해소", False, "111111")],
    "오차 감소는 2~3%로 작고 통계적으로 미확인: 오차 대부분이 날마다의 흔들림",
    "연도 간 차이는 확인되지 않음 (와일드 p > 0.1)",
    f"다만 혼잡 해소는 연도별 {MINUS}1.15 ~ {MINUS}2.33km/h로 크게 흔들림 → 시간대별 반영의 이점 미확인"],
    sz=1500)

# ============================================================
# 부록: 예측 성능 비교·연도별 결과 세부
# ============================================================
sD = new_slide("부록", ": 예측 성능 비교 및 연도별 강우 효과 세부 결과")
header(sD, 1.24, 3.10, 10.2, "시간대별 강우 시 평균 오차 (2026년 검증, km/h)")
rows = [["시간대", "비 미반영", "1개", "시간대별", "구간×시간대별", "% 시간대별"]]
for p in PERIODS:
    r = mae_p.loc[p]
    rows.append([p] + [f"{r[m]:.2f}" for m in ["L0", "L1", "L2", "L3", "G2"]])
table(sD, 1.24, 3.78, [1.9, 1.6, 1.4, 1.6, 2.0, 1.7], rows, row_h=0.40, sz=1400)

header(sD, 1.24, 6.85, 10.2, "연도별 강우 시 평균속도 차이 (km/h, 괄호는 강우일 수)")
rows = [["시간대", "2024년", "2025년", "2026년", "연도 간 동일 (와일드 p)"]]
for p in PERIODS:
    sub = yr[yr["시간대"] == p].set_index("연도")
    rows.append([p] + [f"{num(sub.loc[y, '계수_kmh'])} ({sub.loc[y, '강우일수']}일)"
                       for y in [2024, 2025, 2026]] + [f"{YEAR_P[p]:.2f}"])
table(sD, 1.24, 7.53, [1.9, 2.0, 2.0, 2.0, 2.3], rows, row_h=0.38, sz=1300)

header(sD, 11.95, 3.10, 6.83, "미리 정한 비교 (강우 시 평균 오차 차이)")
rows = [["비교", "차이", "95% 신뢰구간"]]
for lab, d, lo, hi in DCOMP:
    rows.append([lab, num(d, 3), f"{num(lo, 3)} ~ {num(hi, 3)}"])
table(sD, 11.95, 3.78, [3.43, 1.2, 2.2], rows, row_h=0.46, sz=1300)
bullets(sD, 11.95, 6.75, 6.65, 3.0, [
    "음수면 앞 모형이 더 정확, 신뢰구간이 0을 포함하면 차이 미확인",
    "신뢰구간: 2026년 강우일 24일을 단위로 한 짝지은 부트스트랩",
    "연도 교차검증(한 해씩 검증) 합산: 비 미반영 1.62 → 시간대별 1.56 → 구간×시간대별 1.54",
    "% 반영과 km/h 반영은 교차검증에서도 차이 없음 (+0.0004)"], sz=1400)

# ============================================================
# 결론 슬라이드 수정 (Part 5)
# ============================================================
C = {sh.shape_id: sh for sh in concl.shapes}
set_first_text(C[2]._element, "Part 5  결론 및 활용")


def set_paras(tf, texts, extra_tpl=None):
    """문단별 첫 run의 글자만 바꾼다. 문단이 모자라면 extra_tpl(또는 마지막 문단)을 복사."""
    ps = tf._txBody.findall(qn("a:p"))
    while len(ps) < len(texts):
        new = copy.deepcopy(extra_tpl if extra_tpl is not None else ps[-1])
        ps[-1].addnext(new)
        ps = tf._txBody.findall(qn("a:p"))
    for p, t in zip(ps, texts):
        runs = p.findall(qn("a:r"))
        runs[0].find(qn("a:t")).text = t
        for r in runs[1:]:
            p.remove(r)
    for p in ps[len(texts):]:
        p.getparent().remove(p)


tbl = C[9].table
normal_p = tbl.cell(1, 1).text_frame._txBody.findall(qn("a:p"))[1]
set_paras(tbl.cell(1, 1).text_frame, ["시간대별로 다르게 떨어짐",
                                       f"혼잡 해소 {MINUS}8.7%, 오후 첨두 통행시간 +79초",
                                       "일부 시간대 구간 간 차이",
                                       "평소 혼잡보다 시간대에 좌우"])
set_paras(tbl.cell(1, 2).text_frame, ["강우 시 교통정보·관리를 집중할 시간대 판단",
                                       "예측에 강우 반영 시 과대예측(0.5km/h) 해소",
                                       "(시간대·구간별 반영의 예측 이점은 미확인)"],
          extra_tpl=normal_p)
set_paras(C[5].text_frame, ["비가 오면 심야·야간을 제외한 시간대에 속도가 떨어지나, 평소 혼잡한 구간일수록 더 떨어지지는 않음",
                            "같은 시간대 안에서는 평소 혼잡 정도와 관계없이 비슷한 비율로 감소",
                            f"전체 {MINUS}0.62km/h는 박재홍 외(2026)의 {MINUS}0.836km/h와 비슷 (직접 비교는 제한적)"])
set_paras(C[33].text_frame, ["비 온 날이 적음 (시간대·연도별 7~14일)",
                             "교통량 미통제로 인과가 아닌 연관성",
                             "혼잡 도심 간선도로 1개 사례",
                             "예측 비교는 관측 강우 사용 (예보 오차 미반영)"])
set_paras(C[36].text_frame, ["분석 기간·도로 확대",
                             "교통량 자료 결합",
                             "강우 시 예측 범위(구간) 평가",
                             "강우강도별 분석"])


# ============================================================
# 표지: 보고서용으로 변경
# ============================================================
COVER = {"교통AI분석모형 기말발표": "교통AI분석모형 기말보고서", "발표자": "작성자",
         "발표일": "제출일", "2026. 12. 14.": "2026. 12. 20."}
for sh in slides[0].shapes:
    if sh.has_text_frame and sh.text_frame.text.strip() in COVER:
        set_first_text(sh._element, COVER[sh.text_frame.text.strip()])


# ============================================================
# 보고서용 정리: 발표용 슬라이드 노트 모두 삭제, 4쪽 '야간' → '야간 비첨두'
# ============================================================
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
for s in prs.slides:
    for rid, rel in list(s.part.rels.items()):
        if rel.reltype == RT.NOTES_SLIDE:
            s.part.drop_rel(rid)
for sh in slides[3].shapes:
    if sh.has_table:
        for row in sh.table.rows:
            for cell in row.cells:
                if cell.text_frame.text.strip() == "야간":
                    r0 = cell.text_frame.paragraphs[0].runs[0]
                    r0.text = "야간 비첨두"
                    for r in cell.text_frame.paragraphs[0].runs[1:]:
                        r._r.getparent().remove(r._r)

# 참고문헌 출처: 분석에 쓰지 않은 강남(400) AWS 표기 삭제 (서초만 사용)
for s in prs.slides:
    for sh in s.shapes:
        if sh.has_text_frame:
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    if "서초(401)·강남(400)" in r.text:
                        r.text = r.text.replace("서초(401)·강남(400)", "서초(401)")

# 11쪽 RQ2 문구를 2쪽 연구 질문과 같게, 12쪽 0.057의 단위(분산모형 계수) 명시
def _replace_in_runs(slide, old, new):
    n = 0
    for sh in slide.shapes:
        tfs = [sh.text_frame] if sh.has_text_frame else []
        if sh.has_table:
            tfs = [c.text_frame for r in sh.table.rows for c in r.cells]
        for tf in tfs:
            for para in tf.paragraphs:
                for r in para.runs:
                    if old in r.text:
                        r.text = r.text.replace(old, new); n += 1
    return n
for s in prs.slides:
    _replace_in_runs(s, "비가 오면 날짜 간 속도 변동성도 커지는가", "비가 오면 같은 시간대의 날짜 간 속도 변동성도 커지는가")
    _replace_in_runs(s, "M2 → M3 감소(0.057)는", "M2 → M3 감소(분산모형 계수 0.057)는")

# ============================================================
# 순서 바꾸기: 새 3장을 7쪽 뒤로, 부록은 맨 뒤
# ============================================================
sld = prs.slides._sldIdLst
ids = list(sld)
newA, newB, newC, newD = ids[-4:]
for e in (newA, newB, newC):
    sld.remove(e)
for k, e in enumerate((newA, newB, newC)):
    sld.insert(7 + k, e)

# 참고문헌(원래 9쪽): 이름을 '참고문헌'으로 바꾸고 맨 뒤로 이동
ref_slide = slides[8]
for sh in ref_slide.shapes:
    if sh.has_text_frame and sh.text_frame.text.strip() == "부록 A5":
        set_first_text(sh._element, "참고문헌")
for e in list(sld):
    if prs.part.related_part(e.get(qn("r:id"))) is ref_slide.part:
        sld.remove(e)
        sld.append(e)
        break

# 쪽 번호(필드의 저장된 글자) 갱신
for i, s in enumerate(prs.slides, 1):
    for f in s.shapes._spTree.iter(qn("a:fld")):
        if f.get("type") == "slidenum":
            f.find(qn("a:t")).text = str(i)

prs.save(OUT)

# ------------------------------------------------------------
# 원본의 [Content_Types].xml Default 항목(jpg 등) 복원, 폴더 항목 없이 다시 압축
# ------------------------------------------------------------
with zipfile.ZipFile(SRC) as z:
    orig_ct = etree.fromstring(z.read("[Content_Types].xml"))
with zipfile.ZipFile(OUT) as z:
    items = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
ct = etree.fromstring(items["[Content_Types].xml"])
have = {d.get("Extension").lower() for d in ct if d.tag.endswith("Default")}
for d in orig_ct:
    if d.tag.endswith("Default") and d.get("Extension").lower() not in have:
        ct.insert(0, copy.deepcopy(d))
        ext = "." + d.get("Extension").lower()
        for o in [o for o in ct if o.tag.endswith("Override") and o.get("PartName").lower().endswith(ext)]:
            ct.remove(o)
items["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", items.pop("[Content_Types].xml"))
    for n, b in items.items():
        z.writestr(n, b)
print("저장:", OUT)
