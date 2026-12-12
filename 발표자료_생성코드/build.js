// 기말발표 PPT 생성 스크립트 (템플릿 디자인 재현, 주황 → 서울시립대 파란색)
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const path = require("path");
const { applyTheme } = require("/mnt/skills/public/pptx/scripts/apply_theme.js");

const A = (f) => path.join(__dirname, "assets", f);
const OUT = path.join(__dirname, "기말발표_전현규.pptx");

const HEX = {
  blue: "014195", mid: "6E8FC9", tint: "E6EDF7", gray: "B8BEC8",
  panel: "EEEEEE", muted: "555555", text: "111111", white: "FFFFFF", line: "9A9A9A",
};
const THEME = {
  name: "UOS Blue",
  headFontFace: "맑은 고딕",
  bodyFontFace: "맑은 고딕",
  colors: {
    dk1: HEX.text, lt1: HEX.white, dk2: HEX.blue, lt2: HEX.panel,
    accent1: HEX.blue, accent2: HEX.mid, accent3: HEX.tint, accent4: HEX.gray,
    accent5: "D9DDE3", accent6: HEX.muted, hlink: HEX.blue, folHlink: HEX.mid,
  },
};

async function icon(Comp, hex, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(Comp, { color: "#" + hex, size: String(size) })
  );
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.defineLayout({ name: "W20", width: 20, height: 11.25 });
  pres.layout = "W20";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "강우 발생에 따른 서울시 도시도로 통행속도 변동성의 시간대별·구간별 차이 분석";
  pres.author = "전현규";
  const C = pres.SchemeColor;
  const COL = {
    blue: C.accent1, mid: C.accent2, tint: C.accent3, gray: C.accent4,
    soft: C.accent5, muted: C.accent6, text: C.text1, white: C.background1, panel: C.background2,
  };
  const S = pres.ShapeType;

  // ───────── 레이아웃 ─────────
  pres.defineSlideMaster({
    title: "TITLE",
    background: { color: COL.panel },
    objects: [
      { image: { path: A("title_frame.png"), x: 0.46, y: 0.38, w: 19.08, h: 10.49 } },
      { line: { x: 0, y: 8.04, w: 20, h: 0, line: { color: HEX.line, width: 0.75 } } },
      { line: { x: 16.72, y: 0, w: 0, h: 11.25, line: { color: HEX.line, width: 0.75 } } },
    ],
    slideNumber: undefined,
    placeholders: [],
  });
  const contentObjects = [
    { image: { path: A("content_frame.png"), x: -0.4, y: -0.39, w: 20.93, h: 11.9 } },
    { line: { x: 0, y: 2.92, w: 20, h: 0, line: { color: HEX.line, width: 0.75 } } },
    { line: { x: 0.4, y: 0, w: 0, h: 11.25, line: { color: HEX.line, width: 0.75 } } },
    { image: { path: A("wordmark.png"), x: 15.55, y: 0.52, w: 3.03, h: 0.42 } },
    { placeholder: { options: { name: "part", type: "body", x: 1.49, y: 0.95, w: 9, h: 0.5,
        fontSize: 17, color: COL.muted, margin: 0, valign: "middle" }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 1.49, y: 1.5, w: 17.3, h: 1.2,
        fontSize: 38, bold: true, color: COL.text, margin: 0, valign: "middle", align: "left" }, text: "" } },
  ];
  pres.defineSlideMaster({
    title: "CONTENT", background: { color: COL.white }, objects: contentObjects,
    slideNumber: { x: 18.6, y: 10.55, w: 0.6, h: 0.35, fontSize: 13, color: HEX.muted, align: "right" },
  });

  const content = (section, part, title) => {
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
    s.addText(part, { placeholder: "part" });
    s.addText(": " + title, { placeholder: "title" });
    return s;
  };
  // 공통 요소
  const panel = (s, x, y, w, h, fill, name) =>
    s.addShape(S.snip1Rect, { x, y, w, h, fill: { color: fill }, line: { type: "none" }, flipH: true,
      rectRadius: 0, objectName: name });
  const txt = (s, t, o) => s.addText(t, Object.assign({ isTextBox: true, margin: 0, fontSize: 20,
    color: COL.text, valign: "top" }, o));

  // ═════════ 1. 표지 ═════════
  pres.addSection({ title: "표지" });
  {
    const s = pres.addSlide({ masterName: "TITLE", sectionTitle: "표지" });
    s.addShape(S.roundRect, { x: 0.78, y: 0.6, w: 6.3, h: 0.74, rectRadius: 0.37,
      fill: { color: COL.text }, line: { type: "none" }, objectName: "top pill" });
    txt(s, "UNIVERSITY OF SEOUL", { x: 1.2, y: 0.6, w: 3.4, h: 0.74, fontSize: 15, color: COL.white,
      valign: "middle", fontFace: "Arial", objectName: "pill text" });
    s.addShape(S.roundRect, { x: 4.75, y: 0.77, w: 2.1, h: 0.4, rectRadius: 0.2,
      fill: { color: COL.blue }, line: { type: "none" }, objectName: "pill accent" });
    s.addShape(S.line, { x: 5.0, y: 0.97, w: 1.55, h: 0, line: { color: HEX.white, width: 1.25, endArrowType: "arrow" },
      objectName: "pill arrow" });

    txt(s, "강우 발생에 따른", { x: 1.83, y: 2.75, w: 14.2, h: 1.0, fontSize: 40, color: COL.muted,
      valign: "middle", objectName: "subtitle" });
    s.addText([
      { text: "서울시 도시도로 통행속도 변동성의", options: { breakLine: true } },
      { text: "시간대별·구간별 차이 분석" },
    ], { x: 1.83, y: 3.8, w: 14.4, h: 2.6, fontSize: 52, bold: true, color: COL.text, margin: 0,
      valign: "top", lineSpacingMultiple: 1.1, isTextBox: true, objectName: "main title" });
    txt(s, "교통AI분석모형 기말발표", { x: 1.83, y: 6.7, w: 10, h: 0.7, fontSize: 26, color: COL.blue,
      bold: true, valign: "middle", objectName: "course" });

    // 서울시립대 휘장 (템플릿의 원형 포인트 자리)
    s.addShape(S.ellipse, { x: 15.42, y: 6.74, w: 2.6, h: 2.6, fill: { color: COL.white },
      line: { color: HEX.blue, width: 1 }, objectName: "seal bg" });
    s.addImage({ path: A("seal.png"), x: 15.57, y: 6.89, w: 2.3, h: 2.3, altText: "서울시립대학교 휘장" });

    const info = [["발표자", "서울시립대학교 스마트시티학과 석사과정 전현규"], ["발표일", "2026. 12. 14."]];
    info.forEach(([k, v], i) => {
      txt(s, k, { x: 1.83, y: 8.75 + i * 0.52, w: 1.3, h: 0.42, fontSize: 17, color: COL.blue, bold: true,
        valign: "middle" });
      txt(s, v, { x: 3.2, y: 8.75 + i * 0.52, w: 10, h: 0.42, fontSize: 17, color: COL.text, valign: "middle" });
    });
    s.addNotes(
      "[약 5초]\n안녕하십니까. 스마트시티학과 석사과정 전현규입니다. " +
      "「강우 발생에 따른 서울시 도시도로 통행속도 변동성의 시간대별·구간별 차이 분석」을 발표하겠습니다."
    );
  }

  // ═════════ 2. 피드백 반영 ═════════
  pres.addSection({ title: "Part 1 연구 개요" });
  {
    const s = content("Part 1 연구 개요", "Part 1  연구 개요", "중간발표 피드백을 반영해 연구를 재설계했다");
    const cols = [
      { x: 1.24, w: 5.3, head: "중간발표" },
      { x: 6.84, w: 5.4, head: "피드백 · 보완 방향" },
      { x: 12.54, w: 6.24, head: "최종 연구" },
    ];
    cols.forEach((c, i) => txt(s, c.head, { x: c.x, y: 3.3, w: c.w, h: 0.5, fontSize: 20, bold: true,
      color: i === 2 ? COL.blue : COL.muted, align: "center", valign: "middle" }));
    const rows = [
      ["분석 대상", "송파대로 2개 링크", "링크 수 확대, 구간 선정 이유", "테헤란로 업무지구 10개 링크"],
      ["분석 기간", "2026년 5~7월, 92일", "강우 표본 보강 (중간발표 계획 이행)", "2024~2026년 6~8월, 평일 188일"],
      ["분석 단위", "링크 × 24시간 비교", "시간대별 · 구간별 분석", "6개 시간대 + 링크별 차이 검정"],
      ["분석 방법", "기초통계 · 검정 · 회귀", "반복관측 · 적은 강우일 고려", "고정효과 회귀 · 이분산 회귀 · 와일드 부트스트랩"],
    ];
    rows.forEach((r, i) => {
      const y = 3.95 + i * 1.68, h = 1.46;
      panel(s, cols[0].x, y, cols[0].w, h, COL.panel, `before ${i + 1}`);
      txt(s, [
        { text: r[0], options: { fontSize: 15, color: COL.muted, bold: true, breakLine: true } },
        { text: r[1], options: { fontSize: 20 } },
      ], { x: cols[0].x + 0.45, y, w: cols[0].w - 0.6, h, valign: "middle", paraSpaceAfter: 4 });
      s.addShape(S.homePlate, { x: cols[1].x, y: y + 0.28, w: cols[1].w, h: h - 0.56,
        fill: { color: COL.white }, line: { color: HEX.blue, width: 1.25 }, objectName: `feedback ${i + 1}` });
      txt(s, r[2], { x: cols[1].x + 0.25, y: y + 0.28, w: cols[1].w - 0.75, h: h - 0.56, fontSize: 18,
        color: COL.blue, align: "center", valign: "middle" });
      panel(s, cols[2].x, y, cols[2].w, h, COL.tint, `after ${i + 1}`);
      txt(s, r[3], { x: cols[2].x + 0.45, y, w: cols[2].w - 0.7, h, fontSize: 21, bold: true, color: COL.blue,
        valign: "middle" });
    });
    s.addNotes(
      "[약 25초]\n중간발표에서는 송파대로 2개 링크, 92일 자료로 연구계획을 발표했습니다. " +
      "링크 수를 늘리고 구간 선정 이유를 밝히라는 피드백을 반영해, 대상을 테헤란로 업무지구 10개 링크로 바꿨습니다. " +
      "강우 표본이 부족하면 기간을 늘리겠다는 계획에 따라 2024년부터 2026년까지 3개년 여름 평일 188일로 확대했고, " +
      "시간대별·구간별 분석과, 반복관측과 적은 강우일을 고려한 검증 방법을 추가했습니다."
    );
  }

  // ═════════ 3. 연구 계기·질문·활용 목표 ═════════
  {
    const s = content("Part 1 연구 개요", "Part 1  연구 개요", "혼잡한 업무지구는 비가 오면 더 막히지 않을까?");
    // 왼쪽: 연구 계기
    s.addShape(S.snip1Rect, { x: 1.24, y: 3.35, w: 7.3, h: 7.25, fill: { color: COL.blue },
      line: { type: "none" }, flipH: true, objectName: "motivation card" });
    s.addImage({ data: await icon(fa.FaCloudRain, HEX.white), x: 1.85, y: 3.95, w: 0.85, h: 0.85, altText: "비 아이콘" });
    txt(s, "연구 계기", { x: 2.95, y: 3.95, w: 4.5, h: 0.85, fontSize: 20, bold: true, color: COL.white, valign: "middle" });
    txt(s, [
      { text: "테헤란로는 평소에도 혼잡한 업무지구", options: { breakLine: true, fontSize: 21 } },
      { text: "“비가 오면 이 구간이", options: { breakLine: true, fontSize: 34, bold: true } },
      { text: "더 막히지 않을까?”", options: { fontSize: 34, bold: true } },
    ], { x: 1.85, y: 5.15, w: 6.4, h: 2.6, color: COL.white, paraSpaceAfter: 10, valign: "top" });
    s.addShape(S.line, { x: 1.85, y: 8.05, w: 6.1, h: 0, line: { color: HEX.mid, width: 1 } });
    txt(s, [
      { text: "문제의식", options: { bold: true, fontSize: 18, breakLine: true } },
      { text: "하루 전체나 모든 구간을 평균하면 시간대·구간별 변화가 서로 상쇄되어 가려질 수 있음", options: { fontSize: 19 } },
    ], { x: 1.85, y: 8.35, w: 6.2, h: 2.0, color: COL.white, paraSpaceAfter: 6 });

    // 오른쪽 위: 연구 질문
    txt(s, "연구 질문", { x: 9.0, y: 3.35, w: 5, h: 0.45, fontSize: 20, bold: true, color: COL.blue, valign: "middle" });
    const rqs = [
      ["RQ1", "비가 오면 평균속도가 시간대·구간별로 다르게 떨어지는가?"],
      ["RQ2", "비가 오면 같은 시간대 속도가 날마다 들쭉날쭉한 정도(변동성)도 커지는가?"],
    ];
    rqs.forEach(([k, v], i) => {
      const y = 3.95 + i * 1.6;
      panel(s, 9.0, y, 9.78, 1.4, COL.panel, k);
      txt(s, k, { x: 9.45, y, w: 1.2, h: 1.4, fontSize: 24, bold: true, color: COL.blue, valign: "middle",
        fontFace: "Arial" });
      txt(s, v, { x: 10.75, y, w: 7.8, h: 1.4, fontSize: 20, valign: "middle" });
    });
    // 오른쪽 아래: 활용 목표
    txt(s, "활용 목표", { x: 9.0, y: 7.35, w: 5, h: 0.45, fontSize: 20, bold: true, color: COL.blue, valign: "middle" });
    const goals = [
      [fa.FaTrafficLight, "실무", "강우 시 교통정보·교통관리를 언제, 어디에 집중할지 판단하는 근거"],
      [fa.FaBrain, "AI 모형", "통행속도 예측 모형에 강우를 어떻게 반영해야 하는지에 대한 시사점"],
    ];
    for (let i = 0; i < goals.length; i++) {
      const [Ic, k, v] = goals[i];
      const x = 9.0 + i * 5.01;
      s.addShape(S.rect, { x, y: 7.95, w: 4.77, h: 2.65, fill: { color: COL.tint }, line: { type: "none" },
        objectName: `goal ${k}` });
      s.addImage({ data: await icon(Ic, HEX.blue), x: x + 0.4, y: 8.25, w: 0.6, h: 0.6, altText: k });
      txt(s, k, { x: x + 1.15, y: 8.25, w: 3.3, h: 0.6, fontSize: 21, bold: true, color: COL.blue, valign: "middle" });
      txt(s, v, { x: x + 0.4, y: 9.0, w: 4.05, h: 1.45, fontSize: 18 });
    }
    s.addNotes(
      "[약 35초]\n이 연구는 단순한 질문에서 출발했습니다. 테헤란로는 업무지구라 평소에도 혼잡한데, 비가 오면 이 구간이 더 막히지 않을까? " +
      "그런데 하루 전체나 모든 구간을 평균하면 시간대·구간별 변화가 서로 상쇄되어 보이지 않을 수 있습니다.\n" +
      "그래서 두 가지를 묻습니다. 첫째, 비가 오면 평균속도가 시간대·구간별로 다르게 떨어지는가. " +
      "둘째, 같은 시간대의 속도가 날마다 얼마나 들쭉날쭉한지, 즉 변동성도 커지는가.\n" +
      "이 답을 통해 실무에서는 강우 시 교통정보와 관리를 언제, 어디에 집중할지, " +
      "AI 모형에서는 속도 예측 모형에 강우를 어떻게 넣어야 하는지에 대한 근거를 얻고자 합니다."
    );
  }

  // ═════════ 4. 기존 연구와 차별성 ═════════
  {
    const s = content("Part 1 연구 개요", "Part 1  연구 개요", "기존 연구와 본 연구의 차별성");
    txt(s, "기존 연구", { x: 1.24, y: 3.3, w: 5, h: 0.45, fontSize: 20, bold: true, color: COL.muted, valign: "middle" });
    const studies = [
      ["정은비 외 (2013)", "서울–춘천고속도로 · 강우수준별 속도 차이, 속도 예측"],
      ["Li et al. (2016)", "홍콩 도시도로 · 밀도·강우강도별 속도 변동계수"],
      ["Vlahogianni & Karlaftis (2012)", "아테네 고속도로 · 강우 시 속도 시계열 변화"],
      ["박재홍 외 (2026)", "진주시 도시부 도로 · 강우 시 평균 주행속도 0.836km/h 감소"],
    ];
    studies.forEach(([k, v], i) => {
      const y = 3.9 + i * 1.32;
      panel(s, 1.24, y, 9.7, 1.14, COL.panel, `study ${i + 1}`);
      txt(s, [
        { text: k, options: { bold: true, fontSize: 18, breakLine: true } },
        { text: v, options: { fontSize: 18, color: COL.muted } },
      ], { x: 1.7, y, w: 9.0, h: 1.14, valign: "middle", paraSpaceAfter: 2 });
    });
    txt(s, "→ 평균·분포 중심, 변동성을 보는 관점은 연구마다 다름", { x: 1.24, y: 9.3, w: 9.7, h: 0.6,
      fontSize: 19, bold: true, color: COL.text, valign: "middle" });
    txt(s, "※ 상세 비교는 부록 A1", { x: 1.24, y: 9.95, w: 9.7, h: 0.45, fontSize: 15, color: COL.muted, valign: "middle" });

    txt(s, "본 연구의 차별성", { x: 11.5, y: 3.3, w: 6, h: 0.45, fontSize: 20, bold: true, color: COL.blue, valign: "middle" });
    const diffs = [
      ["01", "날짜 간 변동성", "같은 링크·시간대 속도가 날마다 얼마나 다른지 분석"],
      ["02", "혼잡 업무지구의 시간대·구간별 차이", "평균하면 상쇄되는 차이를 나누어 확인"],
      ["03", "반복관측·적은 강우일 고려", "날짜 단위 묶음, 와일드 부트스트랩으로 검증"],
    ];
    diffs.forEach(([n, k, v], i) => {
      const y = 3.9 + i * 2.13;
      s.addShape(S.rect, { x: 11.5, y, w: 7.28, h: 1.93, fill: { color: i === 0 ? COL.blue : COL.tint },
        line: { type: "none" }, objectName: `diff ${n}` });
      const fg = i === 0 ? COL.white : COL.blue;
      txt(s, n, { x: 11.9, y: y + 0.2, w: 1.0, h: 0.7, fontSize: 30, bold: true, color: fg, fontFace: "Arial",
        valign: "middle" });
      txt(s, k, { x: 13.0, y: y + 0.2, w: 5.6, h: 0.7, fontSize: 21, bold: true, color: fg, valign: "middle" });
      txt(s, v, { x: 13.0, y: y + 0.95, w: 5.6, h: 0.8, fontSize: 18, color: i === 0 ? COL.white : COL.text });
    });
    s.addNotes(
      "[약 25초]\n기존 연구는 고속도로의 강우수준별 속도, 도시도로의 밀도별 속도 변동계수, 속도 시계열 특성, " +
      "그리고 진주시 도시부 도로의 평균 주행속도 감소 등을 다뤘습니다. 주로 평균과 분포에 초점이 있었고, 변동성을 보는 관점은 연구마다 달랐습니다.\n" +
      "본 연구는 같은 링크·시간대의 날짜 간 변동성을, 혼잡한 업무지구에서 시간대·구간별로 나누어, " +
      "반복관측과 적은 강우일을 고려한 방법으로 검증했다는 점이 다릅니다.\n" +
      "(※ 선행연구 수치는 발표 전 원문으로 재확인)"
    );
  }

  // ═════════ 5. 분석 대상 ═════════
  pres.addSection({ title: "Part 2 분석 설계" });
  {
    const s = content("Part 2 분석 설계", "Part 2  분석 설계", "테헤란로 업무지구 10개 링크, 3개년 여름 평일");
    s.addImage({ path: A("map.jpg"), x: 1.24, y: 3.3, w: 10.6, h: 10.6 * 1940 / 3700,
      altText: "테헤란로 강남역~포스코사거리 분석 구간 지도" });
    const rx = 12.3, rw = 6.48;
    txt(s, [
      { text: "선정 이유", options: { bold: true, color: COL.blue, fontSize: 20, breakLine: true } },
      { text: "업무지구라 시간대별 교통 수요 변화가 뚜렷하고, 연속된 5개 구간을 비교할 수 있음", options: { fontSize: 18 } },
    ], { x: rx, y: 3.3, w: rw, h: 1.75, paraSpaceAfter: 6 });
    txt(s, [
      { text: "자료", options: { bold: true, color: COL.blue, fontSize: 20, breakLine: true } },
      { text: "TOPIS 1시간 통행속도 + 서초 AWS 시간강수량 (2024~2026년 6~8월, 공휴일 제외 평일)", options: { fontSize: 18 } },
    ], { x: rx, y: 5.15, w: rw, h: 1.75, paraSpaceAfter: 6 });
    const stats = [["44,770", "분석 관측(건)"], ["188", "평일(일)"], ["68", "비 온 날(일)"]];
    stats.forEach(([v, k], i) => {
      const x = rx + i * 2.2;
      s.addShape(S.rect, { x, y: 7.05, w: 2.04, h: 1.8, fill: { color: i === 2 ? COL.blue : COL.panel },
        line: { type: "none" }, objectName: `stat ${k}` });
      txt(s, v, { x, y: 7.2, w: 2.04, h: 0.9, fontSize: i === 0 ? 30 : 36, bold: true, align: "center",
        valign: "middle", color: i === 2 ? COL.white : COL.blue, fontFace: "Arial" });
      txt(s, k, { x, y: 8.1, w: 2.04, h: 0.55, fontSize: 16, align: "center", valign: "middle",
        color: i === 2 ? COL.white : COL.muted });
    });
    const periods = [
      ["심야·새벽", "00~07시"], ["오전 첨두", "07~10시"], ["주간 비첨두", "10~16시"],
      ["오후 첨두", "16~19시"], ["혼잡 해소", "19~21시"], ["야간 비첨두", "21~24시"],
    ];
    periods.forEach(([k, v], i) => {
      const x = 1.24 + i * 2.95, hi = i === 4;
      s.addShape(S.roundRect, { x, y: 9.3, w: 2.74, h: 1.15, rectRadius: 0.2,
        fill: { color: hi ? COL.blue : COL.white }, line: { color: HEX.blue, width: 1 }, objectName: `period ${k}` });
      txt(s, [
        { text: k, options: { bold: true, fontSize: 18, breakLine: true } },
        { text: v, options: { fontSize: 15 } },
      ], { x, y: 9.3, w: 2.74, h: 1.15, align: "center", valign: "middle", color: hi ? COL.white : COL.blue });
    });
    s.addNotes(
      "[약 25초]\n분석 대상은 강남역부터 포스코사거리까지 5개 구간, 양방향 10개 링크입니다. " +
      "삼성역 쪽은 대규모 공사의 영향을 줄이기 위해 제외했습니다.\n" +
      "TOPIS 1시간 통행속도와 서초 AWS 시간강수량을 결합해, 공휴일을 제외한 평일 44,770건을 분석했고, 비가 관측된 날은 68일입니다. " +
      "시간대는 교통 특성에 따라 6개로 나눴고, 이 중 19시부터 21시를 혼잡 해소 시간대로 설정했습니다."
    );
  }

  // ═════════ 6. 분석 방법 ═════════
  {
    const s = content("Part 2 분석 설계", "Part 2  분석 설계", "단계적으로 더 엄격하게 검증했다");
    const steps = [
      ["STEP 1", "기초통계", "강우·비강우 평균속도, SD, CV", "변화 양상 탐색"],
      ["STEP 2", "고정효과 회귀", "평균속도 차이", "링크·시간대, 월, 요일마다 원래 다른 속도 수준 통제"],
      ["STEP 3", "이분산 회귀", "평균과 변동성을 동시에 추정", "평균 차이가 변동성으로 잘못 계산되는 것 방지"],
      ["STEP 4", "와일드 부트스트랩", "핵심 p값 재검증", "비 온 날이 적으면 기존 검정이 결과를 과장 (시뮬레이션으로 확인)"],
    ];
    const fills = [COL.panel, COL.soft, COL.tint, COL.blue];
    steps.forEach(([n, m, w, why], i) => {
      const x = 1.24 + i * 4.48, y = 3.35, cw = 4.1, ch = 5.85, dark = i === 3;
      s.addShape(S.snip1Rect, { x, y, w: cw, h: ch, fill: { color: fills[i] }, line: { type: "none" },
        flipH: true, objectName: `step ${i + 1}` });
      const fg = dark ? COL.white : COL.text, accent = dark ? COL.white : COL.blue;
      txt(s, n, { x: x + 0.4, y: y + 0.45, w: 3.3, h: 0.45, fontSize: 16, bold: true, color: accent, fontFace: "Arial" });
      txt(s, m, { x: x + 0.4, y: y + 0.95, w: 3.4, h: 0.7, fontSize: 25, bold: true, color: accent, valign: "middle" });
      txt(s, [
        { text: "확인한 것", options: { bold: true, fontSize: 15, color: dark ? COL.white : COL.muted, breakLine: true } },
        { text: w, options: { fontSize: 18, color: fg } },
      ], { x: x + 0.4, y: y + 1.95, w: 3.35, h: 1.5, paraSpaceAfter: 4 });
      txt(s, [
        { text: "선택 이유", options: { bold: true, fontSize: 15, color: dark ? COL.white : COL.muted, breakLine: true } },
        { text: why, options: { fontSize: 18, color: fg } },
      ], { x: x + 0.4, y: y + 3.6, w: 3.35, h: 2.1, paraSpaceAfter: 4 });
      if (i < 3) s.addShape(S.chevron, { x: x + cw + 0.08, y: y + 2.7, w: 0.22, h: 0.45,
        fill: { color: COL.mid }, line: { type: "none" }, objectName: `arrow ${i + 1}` });
    });
    s.addShape(S.rect, { x: 1.24, y: 9.55, w: 17.54, h: 1.0, fill: { color: COL.tint }, line: { type: "none" },
      objectName: "cluster note" });
    s.addImage({ data: await icon(fa.FaCalendarAlt, HEX.blue), x: 1.6, y: 9.77, w: 0.56, h: 0.56, altText: "달력" });
    txt(s, [
      { text: "모든 검정에 날짜 단위 묶음 반영  ", options: { bold: true, color: COL.blue } },
      { text: "같은 날의 관측은 날씨·교통 상황을 공유해 서로 닮았으므로, 날짜를 하나의 묶음으로 보고 불확실성을 계산", options: {} },
    ], { x: 2.4, y: 9.55, w: 16.1, h: 1.0, fontSize: 18, valign: "middle" });
    s.addNotes(
      "[약 35초]\n분석은 단계적으로 엄격하게 진행했습니다. 기초통계로 양상을 확인하고, 고정효과 회귀로 링크·시간대, 월, 요일마다 원래 다른 속도 수준을 통제했습니다.\n" +
      "변동성은 이분산 회귀로 평균과 동시에 추정했습니다. 평균을 잘못 맞추면 그 차이가 변동성으로 잘못 계산되기 때문입니다.\n" +
      "마지막으로, 비 온 날이 적으면 기존 검정이 결과를 과장한다는 것을 시뮬레이션으로 확인하고, 핵심 p값을 와일드 부트스트랩으로 다시 검증했습니다. " +
      "모든 검정에서 같은 날 관측끼리 닮은 점을 반영했습니다."
    );
  }

  // 차트 공통 옵션
  const chartBase = () => ({
    catAxisLabelFontSize: 17, valAxisLabelFontSize: 15, catAxisLabelColor: HEX.text, valAxisLabelColor: HEX.muted,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valGridLine: { color: "D9D9D9", size: 0.75 }, catGridLine: { style: "none" },
    catAxisLineShow: true, catAxisLineColor: "777777", valAxisLineShow: false,
    showLegend: false, showValue: false, barGapWidthPct: 60,
    showTitle: true, titleFontSize: 19, titleColor: HEX.text, titleFontFace: "+mn-lt", titleBold: true,
    catAxisLabelPos: "low",
  });

  // ═════════ 7. 결과 1: 평균속도 ═════════
  pres.addSection({ title: "Part 3 분석 결과" });
  {
    const s = content("Part 3 분석 결과", "Part 3  분석 결과", "비가 오면 속도가 떨어지고, 그 크기는 시간대·구간마다 다르다");
    s.addShape(S.rect, { x: 1.24, y: 3.3, w: 11.0, h: 7.3, fill: { color: COL.white },
      line: { color: "D9D9D9", width: 0.75 }, objectName: "chart frame" });
    const labels = ["심야·새벽", "오전 첨두", "주간 비첨두", "오후 첨두", "혼잡 해소", "야간 비첨두"];
    const vals = [-0.1609, -0.7557, -0.7637, -1.0300, -1.6720, -0.1229];
    const cat = labels.map((l, i) => `${l}\n${vals[i].toFixed(2).replace("-", "−")}`);
    s.addChart(pres.charts.BAR, [{ name: "강우 시 평균속도 차이(km/h)", labels: cat, values: vals }], Object.assign(chartBase(), {
      x: 1.4, y: 3.45, w: 10.7, h: 6.4, barDir: "col",
      title: "시간대별 강우 시 평균속도 차이 (km/h, 95% 신뢰구간)",
      chartColors: [HEX.gray, HEX.mid, HEX.mid, HEX.mid, HEX.blue, HEX.gray],
      valAxisMinVal: -2.5, valAxisMaxVal: 0.5, valAxisMajorUnit: 0.5, valAxisLabelFormatCode: "0.0",
    }));
    txt(s, "회색: 통계적으로 유의하지 않음 · 고정효과 회귀, 날짜 묶음 표준오차", { x: 1.6, y: 9.95, w: 10.4, h: 0.45,
      fontSize: 15, color: COL.muted, valign: "middle" });

    const rx = 12.65, rw = 6.13;
    s.addShape(S.rect, { x: rx, y: 3.3, w: rw, h: 2.2, fill: { color: COL.panel }, line: { type: "none" }, objectName: "overall" });
    txt(s, "전체 평균 차이", { x: rx + 0.4, y: 3.5, w: 5.5, h: 0.45, fontSize: 17, color: COL.muted, valign: "middle" });
    txt(s, [
      { text: "−0.62", options: { fontSize: 48, bold: true, color: COL.blue, fontFace: "Arial" } },
      { text: " km/h", options: { fontSize: 22, color: COL.blue } },
    ], { x: rx + 0.4, y: 3.95, w: 5.5, h: 0.95, valign: "middle" });
    txt(s, "와일드 부트스트랩 p < 0.001", { x: rx + 0.4, y: 4.9, w: 5.5, h: 0.45, fontSize: 16, color: COL.muted, valign: "middle" });

    txt(s, [
      { text: "시간대 간 차이", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "한산한 심야·야간은 유의하지 않음, 혼잡 해소 시간대 감소가 가장 큼 (시간대 간 동일성 p < 0.001)", options: { fontSize: 17 } },
    ], { x: rx, y: 5.75, w: rw, h: 1.75, fontSize: 19, paraSpaceAfter: 4 });
    txt(s, [
      { text: "구간 간 차이", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "심야·새벽, 오전 첨두, 주간 비첨두에서 구간마다 비 효과가 다름 (보정 후 p < 0.01)", options: { fontSize: 17 } },
    ], { x: rx, y: 7.55, w: rw, h: 1.6, fontSize: 19, paraSpaceAfter: 4 });
    s.addShape(S.rect, { x: rx, y: 9.35, w: rw, h: 1.25, fill: { color: COL.blue }, line: { type: "none" }, objectName: "rq1 answer" });
    txt(s, [
      { text: "RQ1  ", options: { bold: true, fontFace: "Arial" } },
      { text: "예 — 혼잡한 시간대일수록 크게 감소", options: { bold: true } },
    ], { x: rx + 0.35, y: 9.35, w: rw - 0.5, h: 1.25, fontSize: 20, color: COL.white, valign: "middle" });
    s.addNotes(
      "[약 65초]\n첫 번째 결과입니다. 링크·시간대, 월, 요일을 통제한 뒤에도 비가 오면 평균속도가 약 0.62km/h 낮았습니다.\n" +
      "그러나 시간대별로 보면 크기가 크게 다릅니다. 한산한 심야·새벽과 야간에는 유의한 차이가 없었고, " +
      "오전 첨두, 주간, 오후 첨두에서는 약 0.8에서 1km/h, 19시부터 21시 혼잡 해소 시간대에는 약 1.67km/h로 가장 크게 감소했습니다. " +
      "시간대 간 차이는 와일드 부트스트랩으로도 유의했습니다.\n" +
      "또 심야·새벽, 오전 첨두, 주간 비첨두 시간대에서는 구간마다 비 효과가 다르다는 것도 확인했습니다.\n" +
      "따라서 첫 번째 질문의 답은 '예'입니다. 비 효과는 시간대와 구간에 따라 다르며, 혼잡한 시간대일수록 크게 나타났습니다."
    );
  }

  // ═════════ 8. 결과 2: 변동성 ═════════
  {
    const s = content("Part 3 분석 결과", "Part 3  분석 결과", "19~21시 변동성 증가 경향은 있으나 통계적으로 확인되지 않았다");
    s.addShape(S.rect, { x: 1.24, y: 3.3, w: 11.0, h: 7.3, fill: { color: COL.white },
      line: { color: "D9D9D9", width: 0.75 }, objectName: "chart frame" });
    const labels = ["심야·새벽", "오전 첨두", "주간 비첨두", "오후 첨두", "혼잡 해소", "야간 비첨두"];
    const vals = [-9.4784, 0.5740, 11.3056, 8.1278, 20.4537, 3.7972];
    const cat = labels.map((l, i) => `${l}\n${vals[i] > 0 ? "+" : "−"}${Math.abs(vals[i]).toFixed(1)}%`);
    s.addChart(pres.charts.BAR, [{ name: "강우 시 표준편차 변화율(%)", labels: cat, values: vals }], Object.assign(chartBase(), {
      x: 1.4, y: 3.45, w: 10.7, h: 6.4, barDir: "col",
      title: "시간대별 강우 시 날짜 간 속도 표준편차 변화율 (%, 95% 신뢰구간)",
      chartColors: [HEX.gray, HEX.gray, HEX.gray, HEX.gray, HEX.mid, HEX.gray],
      valAxisMinVal: -30, valAxisMaxVal: 50, valAxisMajorUnit: 10, valAxisLabelFormatCode: "0",
    }));
    txt(s, "이분산 회귀 (평균: 링크·시간대별 비 효과 반영) · 신뢰구간은 날짜 묶음 표준오차 기준", { x: 1.6, y: 9.95, w: 10.4,
      h: 0.45, fontSize: 15, color: COL.muted, valign: "middle" });

    const rx = 12.65, rw = 6.13;
    txt(s, "혼잡 해소(19~21시) +20.5%의 p값", { x: rx, y: 3.3, w: rw, h: 0.5, fontSize: 19, bold: true,
      color: COL.blue, valign: "middle" });
    const ps = [["0.014", "기존 검정"], ["0.051", "와일드 부트스트랩"], ["0.31", "다중검정 보정 후"]];
    ps.forEach(([v, k], i) => {
      const y = 3.95 + i * 1.22, last = i === 2;
      s.addShape(S.rect, { x: rx, y, w: rw, h: 1.02, fill: { color: last ? COL.blue : COL.panel }, line: { type: "none" },
        objectName: `p ${k}` });
      txt(s, "p = " + v, { x: rx + 0.35, y, w: 2.9, h: 1.02, fontSize: 28, bold: true, fontFace: "Arial",
        color: last ? COL.white : COL.blue, valign: "middle" });
      txt(s, k, { x: rx + 3.25, y, w: 2.75, h: 1.02, fontSize: 18, color: last ? COL.white : COL.text, valign: "middle" });
    });
    txt(s, [
      { text: "전체 시간대로 합치면 +3.4% (p = 0.27)", options: { bold: true, breakLine: true } },
      { text: "시간대별 효과가 서로 상쇄됨", options: { fontSize: 17, color: COL.muted } },
    ], { x: rx, y: 7.7, w: rw, h: 1.3, fontSize: 18, paraSpaceAfter: 4, valign: "middle" });
    s.addShape(S.rect, { x: rx, y: 9.35, w: rw, h: 1.25, fill: { color: COL.tint }, line: { color: HEX.blue, width: 1.25 },
      objectName: "rq2 answer" });
    txt(s, [
      { text: "RQ2  ", options: { bold: true, fontFace: "Arial" } },
      { text: "경향은 있으나 확인되지 않음", options: { bold: true, breakLine: true } },
      { text: "19~21시 비 온 날 22일", options: { fontSize: 16 } },
    ], { x: rx + 0.35, y: 9.35, w: rw - 0.5, h: 1.25, fontSize: 20, color: COL.blue, valign: "middle" });
    s.addNotes(
      "[약 45초]\n두 번째 질문, 변동성입니다. 혼잡 해소 시간대에 비가 오면 날짜 간 속도의 표준편차가 약 20% 큰 것으로 추정되었습니다.\n" +
      "기존 검정으로는 p가 0.014였지만, 비 온 날이 22일뿐이라 적은 표본에 맞는 와일드 부트스트랩으로는 0.051, " +
      "6개 시간대 다중검정 보정 후에는 0.31이었습니다. 와일드 부트스트랩은 이 결과를 보기 전에, 시뮬레이션 결과를 근거로 미리 정한 기준입니다.\n" +
      "또 전체 시간대로 합치면 3.4%로 줄어드는데, 시간대별 효과가 서로 상쇄되기 때문입니다.\n" +
      "그래서 두 번째 질문의 답은 '경향은 있으나 통계적으로 확인되지 않았다'입니다."
    );
  }

  // ═════════ 9. 결론 ═════════
  pres.addSection({ title: "Part 4 결론 및 활용" });
  {
    const s = content("Part 4 결론 및 활용", "Part 4  결론 및 활용", "시간대·구간별 보정의 근거는 확보, 변동성 보정은 추가 검증 필요");
    const hd = (t) => ({ text: t, options: { bold: true, color: COL.white, fill: { color: COL.blue }, fontSize: 18 } });
    const cell = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 18, color: COL.text }, o) });
    const ok = (t) => cell(t, { bold: true, color: COL.blue });
    const rows = [
      [hd("활용 목표"), hd("결과"), hd("시사점")],
      [cell("실무: 언제·어디에 집중?", { bold: true }), cell("혼잡·혼잡 해소 시간대에 큰 감소, 구간 차이 존재"),
        ok("✔ 일괄 보정보다 시간대·구간별 교통정보·관리")],
      [cell("AI 모형: 강우 반영 방법?", { bold: true }), cell("비 효과가 시간대·구간에 따라 다름"),
        ok("✔ 강우를 시간대·구간과의 상호작용으로 반영")],
      [cell("예측 범위(불확실성) 보정?", { bold: true }), cell("변동성 증가 경향, 통계적으로 미확인"),
        cell("△ 근거 부족, 강우일을 늘려 검증 필요", { bold: true, color: COL.muted })],
    ];
    s.addTable(rows, { x: 1.24, y: 3.3, w: 17.54, colW: [4.4, 6.2, 6.94], rowH: [0.65, 1.05, 1.05, 1.05],
      border: { type: "solid", color: "D9D9D9", pt: 0.75 }, fill: { color: COL.white }, valign: "middle",
      margin: [0.08, 0.2, 0.08, 0.2] });

    const boxes = [
      ["연구 계기에 대한 답", [
        "비가 오면 특히 혼잡한 시간대에 속도가 더 떨어진다",
        "전체 −0.62km/h는 박재홍 외(−0.836km/h)와 비슷한 크기 (자료·모형이 달라 직접 비교는 제한적)",
      ], COL.blue],
      ["한계", [
        "비 온 날이 적음 (68일, 19~21시 22일)",
        "교통량 미통제 → 인과가 아닌 연관성",
        "혼잡 도심 간선도로 1개 사례",
      ], COL.panel],
      ["향후 과제", [
        "분석 기간·도로 확대",
        "교통량 자료 결합",
        "강우강도별 분석",
      ], COL.panel],
    ];
    const bw = [7.1, 5.07, 4.77];
    let bx = 1.24;
    boxes.forEach(([k, items, fill], i) => {
      const dark = i === 0;
      s.addShape(S.snip1Rect, { x: bx, y: 7.6, w: bw[i], h: 3.0, fill: { color: fill }, line: { type: "none" },
        flipH: true, objectName: k });
      txt(s, k, { x: bx + 0.4, y: 7.85, w: bw[i] - 0.7, h: 0.5, fontSize: 20, bold: true,
        color: dark ? COL.white : COL.blue, valign: "middle" });
      txt(s, items.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < items.length - 1 } })), {
        x: bx + 0.4, y: 8.45, w: bw[i] - 0.7, h: 2.05, fontSize: 18, color: dark ? COL.white : COL.text,
        paraSpaceAfter: 6 });
      bx += bw[i] + 0.3;
    });
    s.addNotes(
      "[약 40초]\n정리하겠습니다. 실무적으로는 강우 시 교통정보와 관리를 일괄 적용하기보다, 혼잡·혼잡 해소 시간대와 구간별로 차등화할 근거를 얻었습니다. " +
      "AI 모형 측면에서는 강우를 하나의 변수로 넣기보다 시간대·구간과의 상호작용으로 반영해야 한다는 시사점을 얻었습니다. " +
      "다만 비 올 때 예측 범위를 넓혀야 하는지는 아직 근거가 부족합니다.\n" +
      "연구 계기에 답하면, 비가 오면 특히 혼잡한 시간대에 속도가 더 떨어졌습니다. 다만 교통량을 통제하지 못해 인과가 아닌 연관성이며, 강우일이 적다는 한계가 있습니다. " +
      "향후 분석 기간과 도로를 넓히고 교통량 자료를 결합해 검증하겠습니다. 감사합니다."
    );
  }

  // ═════════ 부록 ═════════
  pres.addSection({ title: "부록 (질의응답용)" });
  // A1 선행연구 상세
  {
    const s = content("부록 (질의응답용)", "부록 A1", "선행연구 상세");
    const hd = (t) => ({ text: t, options: { bold: true, color: COL.white, fill: { color: COL.blue }, fontSize: 17 } });
    const c = (t, b) => ({ text: t, options: { fontSize: 16, bold: !!b } });
    s.addTable([
      [hd("연구"), hd("대상"), hd("주요 분석내용 및 결과")],
      [c("정은비 외 (2013)", 1), c("서울–춘천고속도로 (서종대교 부근)"), c("RWIS·VDS 5분 자료로 강우수준 구분 기준 도출, 분산분석(강우수준별 속도·교통량 차이), 인공신경망 속도예측")],
      [c("Li et al. (2016)", 1), c("홍콩 도시도로 (Gloucester Road)"), c("교통밀도·강우강도별 10분 집계속도 변동계수(CVS) 분석 → 강우 시 저밀도에서 CVS 증가, 고밀도에서 감소")],
      [c("Vlahogianni & Karlaftis (2012)", 1), c("아테네 Attica Tollway"), c("1분 단위 차로별 속도 시계열의 재현정량분석(RQA) → 강우 시 평상시와 다른 속도 변화 양상")],
      [c("박재홍 외 (2026)", 1), c("진주시 도시부 도로 (453개 링크)"), c("15분 주행속도의 강우·비강우 비교, K-S 검정, 선형 혼합효과 모형 → 강우 시 평균 주행속도 0.836km/h 감소")],
      [c("본 연구", 1), c("서울 테헤란로 (10개 링크, 3개년 여름 평일)"), c("고정효과 회귀, 이분산 회귀, 와일드 부트스트랩 → 평균속도 감소의 시간대·구간별 차이, 날짜 간 변동성 검증", 1)],
    ], { x: 1.24, y: 3.3, w: 17.54, colW: [3.9, 4.6, 9.04], rowH: [0.6, 1.15, 1.15, 1.15, 1.15, 1.15],
      border: { type: "solid", color: "D9D9D9", pt: 0.75 }, valign: "middle", margin: [0.08, 0.2, 0.08, 0.2], color: HEX.text });
    s.addNotes("질의응답용. 선행연구 수치와 내용은 발표 전 원문으로 재확인.");
  }
  // A2 평균모형 설정과 변동성
  {
    const s = content("부록 (질의응답용)", "부록 A2", "평균을 덜 맞추면 가짜 변동성이 생긴다");
    s.addChart(pres.charts.BAR, [{ name: "모형별 표준편차 변화율(%)", labels: ["M1 (비 효과 1개)\n+7.8%", "M2 (시간대별 6개)\n+6.4%", "M3 (링크×시간대 60개)\n+3.4%"],
      values: [7.79, 6.37, 3.39] }], Object.assign(chartBase(), {
      x: 1.24, y: 3.3, w: 10.5, h: 7.0, barDir: "col",
      title: "전체 강우 시 표준편차 변화율 (%, 95% 신뢰구간)",
      chartColors: [HEX.gray, HEX.mid, HEX.blue],
      valAxisMinVal: -5, valAxisMaxVal: 20, valAxisMajorUnit: 5, valAxisLabelFormatCode: "0",
    }));
    txt(s, [
      { text: "평균모형에서 비 효과를 어떻게 넣었나", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "M1 → M2 → M3로 갈수록 평균속도를 더 자세히 맞춤", options: { breakLine: true } },
      { text: " ", options: { breakLine: true } },
      { text: "결과", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "M1 +7.8% (p = 0.013) → M2 +6.4% (p = 0.038) → M3 +3.4% (p = 0.27)", options: { breakLine: true } },
      { text: " ", options: { breakLine: true } },
      { text: "해석", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "평균을 덜 맞추면 못 맞춘 만큼이 변동성으로 계산됨. M2 → M3 감소(0.057)는 모수 증가로 생기는 감소(약 0.015)의 약 4배", options: {} },
    ], { x: 12.3, y: 3.5, w: 6.48, h: 6.8, fontSize: 18, paraSpaceAfter: 4 });
    s.addNotes("질의응답용. 10·11번 이분산 회귀 결과. 하루(2025-08-06)만 제외해도 M2의 유의성이 사라짐(p = 0.084).");
  }
  // A3 시뮬레이션
  {
    const s = content("부록 (질의응답용)", "부록 A3", "비 온 날이 적으면 기존 검정은 결과를 과장한다");
    const hd = (t) => ({ text: t, options: { bold: true, color: COL.white, fill: { color: COL.blue }, fontSize: 18, align: "center" } });
    const c = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 18, align: "center" }, o) });
    s.addTable([
      [hd("검정"), hd("기존 방식"), hd("와일드 부트스트랩")],
      [c("평균속도: 시간대별 구간 차이", { align: "left", bold: true }), c("15~38%"), c("4~7%", { bold: true, color: COL.blue })],
      [c("변동성: 시간대별 비 효과", { align: "left", bold: true }), c("8~12.5%"), c("6.7~10.8%", { bold: true, color: COL.blue })],
    ], { x: 1.24, y: 3.5, w: 11.5, colW: [5.3, 3.0, 3.2], rowH: [0.65, 1.0, 1.0],
      border: { type: "solid", color: "D9D9D9", pt: 0.75 }, valign: "middle", margin: [0.08, 0.2, 0.08, 0.2], color: HEX.text });
    txt(s, "실제로는 효과가 없도록 만든 가상자료에서 “효과가 있다”고 잘못 판단한 비율 (정상이면 약 5%)", {
      x: 1.24, y: 6.35, w: 11.5, h: 0.9, fontSize: 17, color: COL.muted });
    s.addShape(S.rect, { x: 13.2, y: 3.5, w: 5.58, h: 6.9, fill: { color: COL.tint }, line: { type: "none" }, objectName: "sim note" });
    txt(s, [
      { text: "읽는 법", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "평균속도 검정은 와일드 부트스트랩으로 오판율이 정상 수준으로 내려감", options: { bullet: true, breakLine: true } },
      { text: "변동성 검정은 어느 방식이든 약간 쉽게 유의하게 나옴 → p가 0.05 근처면 보수적으로 해석", options: { bullet: true, breakLine: true } },
      { text: "가상자료 결과이며 실제 연구 결과가 아님", options: { bullet: true } },
    ], { x: 13.55, y: 3.8, w: 4.9, h: 6.4, fontSize: 18, paraSpaceAfter: 10 });
    s.addNotes("질의응답용. 변동성 시뮬레이션은 120회로, 비율 자체에 ±2%p 정도 오차가 있음.");
  }
  // A4 19~21시 링크별
  {
    const s = content("부록 (질의응답용)", "부록 A4", "혼잡 해소 시간대(19~21시) 링크별 비 효과");
    const hd = (t) => ({ text: t, options: { bold: true, color: COL.white, fill: { color: COL.blue }, fontSize: 16, align: "center" } });
    const data = [
      ["역삼역→국기원입구", -3.080, -5.660, -0.500], ["선릉역→포스코사거리", -3.006, -4.705, -1.307],
      ["센터필드→선릉역", -1.912, -2.859, -0.965], ["포스코사거리→선릉역", -1.575, -2.553, -0.597],
      ["선릉역→센터필드", -1.533, -2.346, -0.720], ["역삼역→센터필드", -1.435, -2.025, -0.845],
      ["국기원입구→역삼역", -1.429, -2.449, -0.409], ["국기원입구→강남역", -1.198, -1.953, -0.444],
      ["센터필드→역삼역", -1.052, -1.763, -0.341], ["강남역→국기원입구", -0.501, -1.198, 0.196],
    ];
    const m = (v) => (v < 0 ? "−" : "") + Math.abs(v).toFixed(2);
    const c = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 15, align: "center" }, o) });
    s.addTable([[hd("구간"), hd("비 효과 (km/h)"), hd("95% 신뢰구간")],
      ...data.map(([k, v, lo, hi]) => [c(k, { align: "left" }), c(m(v), { bold: true }), c(`[${m(lo)}, ${m(hi)}]`)])],
      { x: 1.24, y: 3.3, w: 10.6, colW: [4.4, 2.8, 3.4], rowH: 0.62, border: { type: "solid", color: "D9D9D9", pt: 0.75 },
        valign: "middle", margin: [0.04, 0.2, 0.04, 0.2], color: HEX.text });
    s.addShape(S.rect, { x: 12.3, y: 3.3, w: 6.48, h: 6.82, fill: { color: COL.tint }, line: { type: "none" }, objectName: "a4 note" });
    txt(s, [
      { text: "10개 링크 비 효과가 같은가?", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "와일드 부트스트랩 p = 0.097, 보정 후 0.19 → 차이 확인 안 됨", options: { breakLine: true } },
      { text: " ", options: { breakLine: true } },
      { text: "왜 특정 구간을 주장할 수 없나", options: { bold: true, color: COL.blue, breakLine: true } },
      { text: "−3.08 구간은 불확실성(SE 1.31)이 다른 구간(0.3~0.5)보다 크고, 이 시간대 비 온 날은 22일뿐", options: { breakLine: true } },
      { text: " ", options: { breakLine: true } },
      { text: "각 링크 신뢰구간은 “0과 다른지”를 본 것이며, “다른 링크보다 큰지”를 검정한 것이 아님", options: { color: COL.muted } },
    ], { x: 12.65, y: 3.6, w: 5.8, h: 6.3, fontSize: 18, paraSpaceAfter: 4 });
    s.addNotes("질의응답용. 13번 모형 B 결과(탐색적 분석). 신뢰구간은 날짜 묶음 표준오차 기준.");
  }
  // A5 참고문헌
  {
    const s = content("부록 (질의응답용)", "부록 A5", "참고문헌 및 자료");
    const refs = [
      "박재홍, 윤천주, 김영록(2026), “주행 데이터를 활용한 강우 시 도시부 도로의 주행속도 변화 분석”, 한국ITS학회논문지, 25(5), 83–95.",
      "정은비, 오철, 홍성민(2013), “도로기상정보시스템(RWIS)과 차량검지기(VDS) 자료를 이용한 강우수준별 통행속도예측”, 한국ITS학회논문지, 12(4), 44–55.",
      "Li, J., Lam, W. H. K., Li, X. (2016), Modeling the effects of rainfall intensity on the heteroscedastic traffic speed dispersion on urban roads, Journal of Transportation Engineering, 142(6), 05016002.",
      "Vlahogianni, E. I., Karlaftis, M. G. (2012), Comparing traffic flow time-series under fine and adverse weather conditions using recurrence-based complexity measures, Nonlinear Dynamics, 69, 1949–1963.",
      "Harvey, A. C. (1976), Estimating regression models with multiplicative heteroscedasticity, Econometrica, 44(3), 461–465.",
      "Cameron, A. C., Gelbach, J. B., Miller, D. L. (2008), Bootstrap-based improvements for inference with clustered errors, Review of Economics and Statistics, 90(3), 414–427.",
      "Kline, P., Santos, A. (2012), A score based approach to wild bootstrap inference, Journal of Econometric Methods, 1(1), 23–41.",
      "Holm, S. (1979), A simple sequentially rejective multiple test procedure, Scandinavian Journal of Statistics, 6(2), 65–70.",
      "자료: 서울시 교통정보센터(TOPIS) 차량통행속도, 2024~2026년 6~8월 / 기상청 기상자료개방포털 AWS 시간자료, 서초(401)·강남(400)",
    ];
    txt(s, refs.map((t, i) => ({ text: t, options: { breakLine: i < refs.length - 1 } })),
      { x: 1.24, y: 3.3, w: 17.54, h: 7.2, fontSize: 17, paraSpaceAfter: 10, color: COL.text });
    s.addNotes("참고문헌. 서지 정보는 제출 전 원문으로 재확인.");
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
