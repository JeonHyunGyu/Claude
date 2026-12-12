# 보고서식으로 2~8페이지 본문 재구성 (사용자 최신 파일 기준)
import copy, io
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

SRC = "in.pptx"; OUT = "out.pptx"
MAP = "/tmp/claude-0/s/672106365092/scratchpad/deck/assets/map_v3.jpg"
BLUE = RGBColor(0x01, 0x41, 0x95); BLACK = RGBColor(0x11, 0x11, 0x11)
GRAY = RGBColor(0x59, 0x59, 0x59); LGRAY = RGBColor(0x80, 0x80, 0x80)
FOOT = "강우 발생에 따른 서울시 도시도로 통행속도 변동성의 시간대별·구간별 차이 분석"

prs = Presentation(SRC)
S = lambda n: prs.slides[n - 1]

def delete(slide, ids):
    for sh in list(slide.shapes):
        if sh.shape_id in ids:
            sh._element.getparent().remove(sh._element)

def shape(slide, sid):
    return [sh for sh in slide.shapes if sh.shape_id == sid][0]

def _bullet(p, lvl, char):
    pPr = p._p.get_or_add_pPr()
    for t in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for e in pPr.findall(qn(t)): pPr.remove(e)
    if char is None:
        pPr.set("marL", "0"); pPr.set("indent", "0")
        etree.SubElement(pPr, qn("a:buNone"))
    else:
        mar = {0: 228600, 1: 457200}[lvl]; ind = {0: -228600, 1: -200000}[lvl]
        pPr.set("marL", str(mar)); pPr.set("indent", str(ind))
        bf = etree.SubElement(pPr, qn("a:buFont")); bf.set("typeface", "Arial")
        bc = etree.SubElement(pPr, qn("a:buChar")); bc.set("char", char)

def text(slide, x, y, w, h, paras, size=17, anchor="t", align=None):
    """paras: list of (runs, opts). runs = [(문자열, {b, color, sz})] 또는 문자열"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    for i, (runs, o) in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if isinstance(runs, str): runs = [(runs, {})]
        lvl = o.get("lvl", 0); bu = o.get("bu", None)
        _bullet(p, lvl, bu)
        if align: p.alignment = align
        if i > 0: p.space_before = Pt(o.get("sb", 6))
        p.line_spacing = o.get("ls", 1.1)
        for t, ro in runs:
            r = p.add_run(); r.text = t
            r.font.size = Pt(ro.get("sz", o.get("sz", size)))
            r.font.bold = ro.get("b", o.get("b", False))
            r.font.color.rgb = ro.get("color", o.get("color", BLACK))
    return tb

def header(slide, x, y, w, label):
    text(slide, x, y, w, 0.45, [([("■ ", {"color": BLUE}), (label, {})], {"b": True, "sz": 20})], anchor="m")
    ln = slide.shapes.add_connector(1, Inches(x), Inches(y + 0.52), Inches(x + w), Inches(y + 0.52))
    ln.line.color.rgb = BLUE; ln.line.width = Pt(1.25)

def B(*runs, lvl=0, sb=8, **kw):
    """글머리표 문단"""
    rr = [(r, {}) if isinstance(r, str) else r for r in runs]
    return (rr, dict(bu="•" if lvl == 0 else "-", lvl=lvl, sb=sb if lvl == 0 else 3, **kw))

def bold(t, color=BLACK): return (t, {"b": True, "color": color})

def _border(tcPr, color="BFBFBF", w=9525):
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = etree.SubElement(tcPr, qn(tag)); ln.set("w", str(w))
        sf = etree.SubElement(ln, qn("a:solidFill")); c = etree.SubElement(sf, qn("a:srgbClr")); c.set("val", color)

def table(slide, x, y, colw, rows, rowh, size=15, head_h=0.48, first_col_fill="F2F2F2",
          bold_cells=(), align_cols=None, first_bold=True):
    nr, nc = len(rows), len(colw)
    gf = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(colw)), Inches(head_h + rowh * (nr - 1)))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow"): tblPr.set(a, "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is not None: sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No Style, No Grid
    for j, w in enumerate(colw): tbl.columns[j].width = Inches(w)
    for i in range(nr): tbl.rows[i].height = Inches(head_h if i == 0 else rowh)
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.12); c.margin_top = c.margin_bottom = Inches(0.04)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]
            if align_cols and j in align_cols: p.alignment = align_cols[j]
            runs = val if isinstance(val, list) else [(val, {})]
            for t, ro in runs:
                r = p.add_run(); r.text = t; r.font.size = Pt(ro.get("sz", size))
                if i == 0:
                    r.font.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)
                else:
                    r.font.bold = ro.get("b", (i, j) in bold_cells or (j == 0 and first_bold))
                    r.font.color.rgb = ro.get("color", BLACK)
            tcPr = c._tc.get_or_add_tcPr()
            _border(tcPr)
            if i == 0: fill = "014195"
            elif j == 0 and first_col_fill: fill = first_col_fill
            else: fill = "FFFFFF"
            sf = etree.SubElement(tcPr, qn("a:solidFill")); cc = etree.SubElement(sf, qn("a:srgbClr")); cc.set("val", fill)
    return gf

def note(slide, x, y, w, lines, h=None, size=11):
    return text(slide, x, y, w, h or 0.22 * len(lines) + 0.05, [(l, {"sb": 1, "ls": 1.0}) for l in lines],
                size=size, anchor="t") if False else text(
        slide, x, y, w, h or 0.22 * len(lines) + 0.05,
        [([(l, {"color": GRAY})], {"sb": 1, "ls": 1.0}) for l in lines], size=size)

def footer(slide):
    text(slide, 1.24, 10.62, 12.0, 0.3, [([(FOOT, {"color": LGRAY})], {})], size=10)

L, R = 1.24, 18.78; FULL = R - L

# ───────── 슬라이드 2 ─────────
s = S(2)
delete(s, {4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 26, 27})
header(s, L, 3.2, 8.6, "중간발표 피드백 반영")
t = shape(s, 5); t.top = Inches(3.9)
header(s, 10.3, 3.2, 8.48, "테헤란로 선정 이유")
text(s, 10.3, 3.95, 8.48, 3.7, [
    B(bold("평소에도 혼잡한 업무지구"), sb=0),
    B("기존 연구에서 교통밀도별로 달랐던 강우 영향을 혼잡 도로에서 확인할 수 있음", lvl=1),
    B(bold("시간대별 교통 수요 변화가 뚜렷함"), sb=18),
    B("출퇴근·업무 시간대에 따라 혼잡 양상이 달라 시간대별 비교에 적합함", lvl=1),
    B(bold("연속된 구간 비교 가능"), sb=18),
    B("강남역~포스코사거리 5개 구간, 양방향 10개 링크", lvl=1),
], size=18)
header(s, L, 7.95, FULL, "연구 질문 및 활용")
table(s, L, 8.6, [1.5, 7.3, 8.74], [
    ["구분", "연구 질문", "활용"],
    ["RQ1", "비가 오면 평균속도가 시간대·구간별로 다르게 떨어지는가?",
     "강우 시 교통정보·관리를 언제, 어디에 집중할지, 예측 모형에 강우를 시간대·구간별로 반영할지 판단"],
    ["RQ2", "비가 오면 같은 시간대 속도의 날짜 간 변동성도 커지는가?",
     "강우 시 속도 예측의 불확실성(오차 범위)을 넓혀야 하는지 판단"],
], rowh=0.72, size=15, align_cols={0: PP_ALIGN.CENTER})

# ───────── 슬라이드 3 ─────────
s = S(3)
delete(s, set(range(4, 28)))
header(s, L, 3.2, FULL, "기존 연구")
table(s, L, 3.9, [4.3, 3.8, 9.44], [
    ["연구", "대상", "주요 내용"],
    ["정은비 외 (2013)", "서울–춘천고속도로", "강우 수준별 속도 차이, 속도 예측"],
    ["Li et al. (2016)", "홍콩 도시도로", "교통밀도·강우강도별 속도 변동계수"],
    ["Vlahogianni & Karlaftis (2012)", "아테네 고속도로", "강우 시 속도 시계열 변화"],
    ["박재홍 외 (2026)", "진주시 도시부 도로", "강우 시 평균 주행속도 0.836km/h 감소"],
], rowh=0.6, size=15)
text(s, L, 6.98, FULL, 0.45, [([("기존 연구는 주로 평균속도와 분포를 다루었으며, 변동성을 보는 관점은 연구마다 다름", {"b": True})], {})], size=17, anchor="m")
header(s, L, 7.75, FULL, "본 연구의 차별성")
text(s, L, 8.5, FULL, 2.0, [
    B(bold("날짜 간 변동성: "), "같은 링크·시간대의 속도가 날마다 얼마나 다른지(표준편차·변동계수)를 분석함", sb=0),
    B(bold("혼잡 업무지구의 시간대·구간별 차이: "), "전체를 평균하면 차이가 상쇄되므로 6개 시간대와 10개 링크로 나누어 분석함", sb=14),
    B(bold("반복 관측·적은 강우일 고려: "), "같은 날 관측을 하나로 묶어 불확실성을 계산하고, 와일드 부트스트랩으로 재검증함", sb=14),
], size=18)

# ───────── 슬라이드 4 ─────────
s = S(4)
delete(s, set(range(5, 33)) - {28})
pic = shape(s, 4)
# 지도 이미지 교체 (라벨 겹침 수정본)
rId = pic._element.blipFill.find(qn("a:blip")).get(qn("r:embed"))
img_part = s.part.related_part(rId)
img_part._blob = open(MAP, "rb").read()
pic.width = Inches(9.6); pic.height = Inches(9.6 * 1940 / 3700); pic.left = Inches(L); pic.top = Inches(3.3)
map_bottom = 3.3 + 9.6 * 1940 / 3700
note(s, L, map_bottom + 0.06, 9.6, ["주: 배경 지도에 분석 구간과 주요 지점을 저자가 표시함"])
X2 = 11.3; W2 = R - X2
header(s, X2, 3.2, W2, "분석 구간")
text(s, X2, 3.9, W2, 1.0, [
    B("강남역~포스코사거리 5개 구간 × 양방향 = 10개 링크", sb=0),
    B("삼성역 쪽 구간은 대규모 공사 영향을 줄이기 위해 제외함"),
], size=16)
header(s, X2, 5.05, W2, "분석 자료")
table(s, X2, 5.72, [1.15, 3.83, 2.5], [
    ["구분", "내용", "출처"],
    ["통행속도", "링크별 1시간 평균 통행속도", "서울시 TOPIS"],
    ["강수량", "서초 AWS 시간 강수량", "기상청 기상자료개방포털"],
    ["기간", "2024~2026년 6~8월 평일(공휴일 제외)", "–"],
], rowh=0.55, size=13, head_h=0.42)
text(s, X2, 8.08, W2, 0.4, [([("분석 관측 44,770건 · 평일 188일 · ", {}), ("비 온 날 68일", {"b": True, "color": BLUE})], {})], size=16, anchor="m")
header(s, L, 8.72, FULL, "시간대 구분")
per = [("심야·새벽", "00~07시"), ("오전 첨두", "07~10시"), ("주간 비첨두", "10~16시"),
       ("오후 첨두", "16~19시"), ("혼잡 해소", "19~21시"), ("야간 비첨두", "21~24시")]
table(s, L, 9.35, [FULL / 6] * 6, [[p for p, _ in per], [h for _, h in per]], rowh=0.4, size=14, head_h=0.4,
      first_col_fill=None, first_bold=False, align_cols={j: PP_ALIGN.CENTER for j in range(6)})
for c in range(6):  # 시간 행은 굵게 하지 않음
    pass
note(s, L, 10.2, FULL, ["※ 통행속도의 시간대별 변화와 선릉역 교통량 조사 지점 자료를 참고해 설정한 본 연구의 분석 기준임 (공식 첨두시간 분류 아님)"])

# ───────── 슬라이드 5 ─────────
s = S(5)
delete(s, set(range(4, 29)))
header(s, L, 3.2, FULL, "단계별 분석 절차")
table(s, L, 3.9, [1.2, 3.0, 4.3, 7.04, 2.0], [
    ["단계", "분석 방법", "확인한 것", "선택 이유", "연구 질문"],
    ["1", "기초통계", "강우·비강우 평균속도, 표준편차, 변동계수", "강우 시 변화 양상을 시간대·구간별로 탐색", "RQ1·RQ2"],
    ["2", "고정효과 회귀", "강우 시 평균속도 차이", "링크·시간대, 연도·월, 요일마다 원래 다른 속도 수준을 통제", "RQ1"],
    ["3", "이분산 회귀", "평균과 변동성을 동시에 추정", "평균 차이가 변동성으로 잘못 계산되는 것을 방지", "RQ2"],
    ["4", "와일드 부트스트랩", "핵심 결과의 p값 재검증", "비 온 날이 적으면 기존 검정이 결과를 과장함 (시뮬레이션으로 확인)", "RQ1·RQ2"],
], rowh=0.85, size=15, align_cols={0: PP_ALIGN.CENTER, 4: PP_ALIGN.CENTER},
   bold_cells={(i, 1) for i in range(1, 5)})
header(s, L, 8.25, FULL, "공통 사항")
text(s, L, 9.0, FULL, 1.6, [
    B(bold("날짜 단위 묶음(군집) 반영: "), "같은 날 관측은 날씨·교통 상황을 공유해 서로 닮았으므로, 날짜를 하나의 묶음으로 보고 불확실성을 계산함", sb=0),
    B(bold("교통량 미포함: "), "전체 링크의 교통량 자료가 없어 모형에 넣지 않았으므로, 결과는 인과효과가 아닌 강우와의 연관성으로 해석함"),
], size=16)

# ───────── 슬라이드 6 ─────────
s = S(6)
delete(s, set(range(6, 25)))
note(s, 1.6, 9.88, 10.4, ["주: 고정효과 회귀(링크×시간, 연도×월, 요일 통제), 95% 신뢰구간은 날짜 묶음 표준오차 기준, 회색은 유의하지 않음",
                         "자료: 서울시 TOPIS, 기상청 AWS (2024~2026년 6~8월 평일)"], size=10)
X3 = 12.65; W3 = R - X3
header(s, X3, 3.2, W3, "주요 결과")
text(s, X3, 3.95, W3, 4.4, [
    B("강우 시 평균속도 전체 ", bold("0.62km/h 감소"), " (와일드 부트스트랩 p < 0.001)", sb=0),
    B("시간대에 따라 감소 폭이 다름 (시간대 간 동일성 p < 0.001)", sb=12),
    B("혼잡 해소(19~21시) −1.67km/h로 가장 큼", lvl=1),
    B("한산한 심야·야간은 유의하지 않음", lvl=1),
    B("심야·새벽, 오전 첨두, 주간 비첨두에서는 구간마다 강우 영향이 다름 (보정 후 p < 0.01)"),
], size=17)
header(s, X3, 8.25, W3, "RQ1에 대한 답")
text(s, X3, 8.95, W3, 1.3, [([("비가 오면 평균속도가 떨어지며, ", {}), ("혼잡한 시간대일수록 감소 폭이 큼", {"b": True, "color": BLUE}),
                            (". 일부 시간대에서는 구간 간 차이도 확인됨", {})], {})], size=17)

# ───────── 슬라이드 7 ─────────
s = S(7)
delete(s, set(range(6, 25)))
note(s, 1.6, 9.88, 10.4, ["주: 이분산 회귀(평균모형에 링크·시간대별 강우 효과 반영), 95% 신뢰구간은 날짜 묶음 표준오차 기준",
                         "자료: 서울시 TOPIS, 기상청 AWS (2024~2026년 6~8월 평일)"], size=10)
header(s, X3, 3.2, W3, "19~21시 +20.5%의 유의성")
table(s, X3, 3.9, [4.1, W3 - 4.1], [
    ["검정 방식", "p값"],
    ["기존 검정 (날짜 묶음 표준오차)", "0.014"],
    [[("와일드 부트스트랩 (판단 기준)", {"b": True, "color": BLUE})], [("0.051", {"b": True, "color": BLUE})]],
    ["다중검정 보정 후 (Holm)", "0.31"],
], rowh=0.52, size=15, head_h=0.45, align_cols={1: PP_ALIGN.CENTER})
header(s, X3, 6.2, W3, "해석")
text(s, X3, 6.92, W3, 2.2, [
    B("소표본에서 과장이 적은 와일드 부트스트랩 기준으로는 유의하지 않음", sb=0),
    B("19~21시 비 온 날이 22일에 불과해 불확실성이 큼"),
    B("전체 시간대로 합치면 +3.4% (p = 0.27)로 시간대별 효과가 상쇄됨"),
], size=16)
header(s, X3, 9.1, W3, "RQ2에 대한 답")
text(s, X3, 9.8, W3, 0.7, [([("증가 경향은 있으나 통계적으로 확인되지 않음", {"b": True, "color": BLUE})], {})], size=16)

# ───────── 슬라이드 8 ─────────
s = S(8)
delete(s, {4, 5, 6, 7, 8, 10, 11, 12, 13})
header(s, L, 3.2, FULL, "연구 질문별 결과와 활용")
t = shape(s, 9); t.top = Inches(3.9)
tbl = t.table
newfirst = ["연구 질문 · 활용", "RQ1 · 교통정보·관리", "RQ1 · 예측 모형", "RQ2 · 예측 불확실성"]
for i, v in enumerate(newfirst):
    p = tbl.cell(i, 0).text_frame.paragraphs[0]
    runs = p.runs; runs[0].text = v
    for r in runs[1:]: r._r.getparent().remove(r._r)
tbl_bottom = 3.9 + t.height / 914400
yb = max(8.0, tbl_bottom + 0.35)
cols = [(L, 7.1, "연구 계기에 대한 답", [
            B("비가 오면 특히 혼잡한 시간대에 속도가 더 떨어짐", sb=0),
            B("전체 −0.62km/h는 박재홍 외(2026)의 −0.836km/h와 비슷한 크기 (자료·모형이 달라 직접 비교는 제한적)")]),
        (8.84, 4.87, "한계", [
            B("비 온 날이 적음 (68일, 19~21시 22일)", sb=0),
            B("교통량 미통제로 인과가 아닌 연관성"),
            B("혼잡 도심 간선도로 1개 사례")]),
        (14.21, 4.57, "향후 과제", [
            B("분석 기간·도로 확대", sb=0),
            B("교통량 자료 결합"),
            B("강우강도별 분석")])]
for x, w, h, paras in cols:
    header(s, x, yb, w, h)
    text(s, x, yb + 0.72, w, 10.5 - (yb + 0.72), paras, size=15)

# 바닥글
for n in range(2, 9): footer(S(n))

# 2페이지 발표 노트: 선정 이유 첫째 문장 수정
nt = S(2).notes_slide.notes_text_frame
for p in nt.paragraphs:
    for r in p.runs:
        if "첫째, 평소에도 혼잡한 업무지구라서" in r.text:
            r.text = r.text.replace("첫째, 평소에도 혼잡한 업무지구라서 '비가 오면 더 막히지 않을까'라는 질문에 맞는 곳입니다.",
                "첫째, 평소에도 혼잡한 업무지구입니다. 기존 연구에서 강우 영향이 교통밀도에 따라 달랐기 때문에, 혼잡한 도로에서는 어떤지 확인하고자 했습니다. '비가 오면 이 구간이 더 막히지 않을까'라는 질문도 여기서 시작했습니다.")
prs.save(OUT)
print("saved", tbl_bottom, yb)
