/*
 * SSLM 인건비 계획 대비 실적 보고서(2022~2026) PPT 생성 스크립트
 *   작성자 · 사용자 · 수정자 : 김도권 (SSLM 경영지원 · 인사)
 *   Copyright (c) 2026 김도권. All rights reserved.
 *
 * 사용법: node build_ppt.js <ppt_data.json> <출력.pptx>
 *   ppt_data.json 은 extract_data.py 가 재계산된 엑셀에서 추출한 값이다(엑셀과 수치 일치).
 * 디자인: SSLM 브랜드 표준(딥 네이비·배터리 틸·라임 포인트, 맑은 고딕, 동심원 모티프, 16:9 와이드)
 */
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");

const [, , DATA_PATH, OUT_PATH, THEME_HELPER] = process.argv;
const D = JSON.parse(fs.readFileSync(DATA_PATH, "utf-8"));
const Y = D.years;
const TOT = D.total;
const LAST = Y[Y.length - 1];

// ---------- SSLM 브랜드 토큰 ----------
const NAVY = "0F2440", NAVY2 = "16314F", TEAL = "0E7C86", LIME = "8BC53F";
const INK = "1A2733", MUTED = "5B6B79", LIGHT_BG = "F4F7F8", WHITE = "FFFFFF", RULE = "E1E6E9";
const FONT = "맑은 고딕";
// 차트 팔레트 (dataviz validator 통과 — 실적=네이비블루, 계획=틸)
const C_ACT = "2D5F9A", C_PLAN = "12A0AA", C_AMBER = "E39B2D", C_VIOLET = "8A6BC9", C_LIME = "7DB83A";
const AUTHOR = "김도권";
const COPY = "© 2026 김도권. All rights reserved.";
const W = 13.333, H = 7.5;

// ---------- 숫자 포맷 ----------
const M = (x) => Math.round(x / 1e6).toLocaleString("ko-KR");
const SM = (x) => (Math.round(x / 1e6) > 0 ? "+" : "") + M(x);
const P1 = (x) => (x * 100).toFixed(1) + "%";
const SN = (x) => (x > 0 ? "+" : "") + x;
const YL = (y) => `${y.year}년`;
const asofTxt = (s) => s.replace(/^(\d{4})-(\d{2})-(\d{2}).*/, (_, a, b, c) => `${a}.${b}.${c}`);
const inProgress = LAST.elapsed < 0.9999;

function makeShadow() {
  return { type: "outer", color: "000000", blur: 8, offset: 2, angle: 45, opacity: 0.10 };
}
async function iconPng(Icon, color, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Icon, { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
function addMembraneMotif(slide, cx, cy, baseR, color, opacity, count = 4, gap = 0.22) {
  for (let i = 0; i < count; i++) {
    const r = baseR + i * gap;
    slide.addShape("ellipse", {
      x: cx - r, y: cy - r, w: r * 2, h: r * 2, fill: { type: "none" },
      line: { color, width: 1.25, transparency: 100 - opacity },
    });
  }
}
function T(slide, text, o) {
  slide.addText(text, Object.assign({ fontFace: FONT, color: INK, margin: 0, isTextBox: true, valign: "top" }, o));
}
function chartBase(extra) {
  return Object.assign({
    catAxisLabelFontFace: FONT, catAxisLabelFontSize: 11, catAxisLabelColor: MUTED,
    valAxisLabelFontFace: FONT, valAxisLabelFontSize: 10, valAxisLabelColor: MUTED,
    valGridLine: { color: RULE, size: 0.75 }, catGridLine: { style: "none" },
    catAxisLineShow: true, catAxisLineColor: "C3CBD1", valAxisLineShow: false,
    dataLabelFontFace: FONT, dataLabelFontSize: 10, dataLabelColor: INK,
    showLegend: true, legendPos: "t", legendFontFace: FONT, legendFontSize: 11, legendColor: INK,
    showTitle: false,
  }, extra);
}
const labels = Y.map(YL);

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = AUTHOR;
  pres.company = "SSLM";
  pres.title = "2022~2026 인건비 계획 대비 실적 분석";
  pres.subject = "연도별 예상(계획) 금액과 실제 지급액 비교 보고 — 작성: 김도권";
  pres.theme = { headFontFace: FONT, bodyFontFace: FONT };

  // ---------- 레이아웃 (슬라이드 마스터) ----------
  // pptxgenjs 는 옵션 객체를 제자리에서 변경하므로 레이아웃마다 새 객체를 만든다
  const footer = () => [
    { text: { text: "SSLM · 인건비 계획 대비 실적 분석 (2022~2026)", options: { x: 0.6, y: 7.02, w: 6, h: 0.3, fontFace: FONT, fontSize: 9, color: MUTED, margin: 0 } } },
    { text: { text: `작성: 경영지원 ${AUTHOR}  |  ${COPY}`, options: { x: 6.2, y: 7.02, w: 5.9, h: 0.3, fontFace: FONT, fontSize: 9, color: MUTED, align: "right", margin: 0 } } },
  ];
  const titlePh = () => ({ placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.62, w: 12.1, h: 0.62, fontFace: FONT, fontSize: 26, bold: true, color: NAVY, align: "left", valign: "top", margin: 0 }, text: "" } });
  const slideNum = () => ({ x: 12.25, y: 7.02, w: 0.5, h: 0.3, fontFace: FONT, fontSize: 9, color: MUTED, align: "right" });
  pres.defineSlideMaster({ title: "SSLM_CONTENT", background: { color: WHITE }, objects: [...footer(), titlePh()], slideNumber: slideNum() });
  pres.defineSlideMaster({ title: "SSLM_CONTENT_LIGHT", background: { color: LIGHT_BG }, objects: [...footer(), titlePh()], slideNumber: slideNum() });
  pres.defineSlideMaster({ title: "SSLM_DARK", background: { color: NAVY }, objects: [] });

  // ---------- 아이콘 ----------
  const ic = {};
  const want = {
    bolt: [fa.FaBolt, LIME], coins: [fa.FaCoins, WHITE], won: [fa.FaWonSign, WHITE], pct: [fa.FaPercent, WHITE],
    users: [fa.FaUsers, WHITE], chart: [fa.FaChartBar, WHITE], scale: [fa.FaBalanceScale, WHITE],
    userPlus: [fa.FaUserPlus, WHITE], userMinus: [fa.FaUserMinus, WHITE], pause: [fa.FaPauseCircle, WHITE],
    receipt: [fa.FaReceipt, WHITE], bulb: [fa.FaLightbulb, WHITE], check: [fa.FaClipboardCheck, WHITE],
    cal: [fa.FaCalendarCheck, WHITE], leaf: [fa.FaLeaf, LIME], info: [fa.FaInfoCircle, TEAL],
    gavel: [fa.FaGavel, TEAL], file: [fa.FaFileExcel, TEAL], searchT: [fa.FaSearchDollar, TEAL],
  };
  for (const [k, [I, c]] of Object.entries(want)) ic[k] = await iconPng(I, c);

  const kicker = (slide, num, label) =>
    T(slide, `${num}  ${label}`, { x: 0.62, y: 0.3, w: 8, h: 0.3, fontSize: 12, bold: true, color: TEAL, charSpacing: 1 });
  const iconDot = (slide, icon, x, y, d = 0.5, fillC = NAVY) => {
    slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fillC }, line: { color: fillC } });
    slide.addImage({ data: icon, x: x + d * 0.26, y: y + d * 0.26, w: d * 0.48, h: d * 0.48 });
  };
  const card = (slide, x, y, w, h, fillC = WHITE, shadow = true) =>
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fillC }, line: { color: fillC }, shadow: shadow ? makeShadow() : undefined });
  const sampleNote = (slide, x = 0.6, y = 6.62) => {
    if (D.sample) T(slide, "※ 본 수치는 엑셀 양식의 예시(가상) 데이터 기준이며, 실제 지급명단 입력 시 동일 구조로 재작성됩니다.", { x, y, w: 9, h: 0.28, fontSize: 10, color: MUTED, italic: true });
  };
  const tableStyle = () => ({ fontFace: FONT, fontSize: 12, color: INK, border: { type: "solid", pt: 0.75, color: "D5DCE1" }, valign: "middle", margin: [0.03, 0.08, 0.03, 0.08] });
  const th = (t, o = {}) => ({ text: t, options: Object.assign({ bold: true, color: WHITE, fill: { color: NAVY }, align: "center" }, o) });
  const td = (t, o = {}) => ({ text: String(t), options: Object.assign({ align: "right" }, o) });

  // =========================================================
  // 1. 표지
  // =========================================================
  pres.addSection({ title: "표지" });
  {
    const s = pres.addSlide({ masterName: "SSLM_DARK", sectionTitle: "표지" });
    addMembraneMotif(s, W - 1.6, H - 1.6, 1.3, TEAL, 35, 5, 0.28);
    addMembraneMotif(s, 1.5, 1.2, 0.6, LIME, 22, 3, 0.2);
    s.addImage({ data: ic.bolt, x: 0.88, y: 2.0, w: 0.45, h: 0.45 });
    T(s, "SSLM  ·  경영지원 보고", { x: 0.9, y: 2.55, w: 8, h: 0.45, fontSize: 18, bold: true, color: TEAL, charSpacing: 2 });
    T(s, "2022~2026 인건비 계획 대비 실적 분석", { x: 0.85, y: 3.05, w: 11, h: 0.9, fontSize: 38, bold: true, color: WHITE });
    T(s, "연도별 예상(계획) 금액과 실제 지급액 비교 · 입사·퇴사·휴직 반영 현황", { x: 0.9, y: 4.05, w: 10.5, h: 0.5, fontSize: 17, color: "B9C6CE" });
    T(s, [
      { text: "보고 대상  ", options: { color: "8696A2" } }, { text: "대표이사", options: { color: WHITE, bold: true, breakLine: true } },
      { text: "작  성  자  ", options: { color: "8696A2" } }, { text: `경영지원 ${AUTHOR}`, options: { color: WHITE, bold: true, breakLine: true } },
      { text: "보  고  일  ", options: { color: "8696A2" } }, { text: "2026. 11.", options: { color: WHITE, bold: true, breakLine: true } },
      { text: "기준 자료  ", options: { color: "8696A2" } }, { text: `${D.source}${inProgress ? `  (2026년은 ${asofTxt(LAST.asof)} 기준)` : ""}`, options: { color: "B9C6CE" } },
    ], { x: 0.9, y: 4.85, w: 10, h: 1.3, fontSize: 13, lineSpacingMultiple: 1.25 });
    T(s, `에스에스엘엠(주) · SSLM Co., Ltd.   |   ${COPY}`, { x: 0.9, y: H - 0.6, w: 9, h: 0.35, fontSize: 10, color: "8696A2" });
    s.addNotes(`[표지] 2022~2026년 5개년 인건비의 계획(예상) 금액과 실제 지급액을 비교한 보고입니다. 작성: 경영지원 ${AUTHOR}.`);
  }

  // =========================================================
  // 2. 보고 요약
  // =========================================================
  pres.addSection({ title: "요약" });
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT_LIGHT", sectionTitle: "요약" });
    kicker(s, "00", "EXECUTIVE SUMMARY");
    s.addText("보고 요약", { placeholder: "title" });
    const y0 = Y[0];
    const kp = [
      { icon: ic.coins, label: "5개년 계획 (기간 안분)", value: M(TOT.plan), unit: "백만원", sub: `연간 계획 합계 ${M(TOT.plan_annual)}백만원` },
      { icon: ic.won, label: "5개년 실제 지급액", value: M(TOT.actual), unit: "백만원", sub: `계획 대비 ${SM(TOT.diff)}백만원` },
      { icon: ic.pct, label: "누적 집행률", value: P1(TOT.rate).replace("%", ""), unit: "%", sub: inProgress ? `${asofTxt(LAST.asof)} 기준 안분 비교` : "실적 ÷ 계획" },
      { icon: ic.users, label: "기말 인원 변화", value: `${y0.base_a}→${LAST.end_a}`, unit: "명", sub: `입사 ${TOT.hire_a}명 · 퇴사 ${TOT.exit_a}명 (5개년)` },
    ];
    const cw = 2.85, gap = 0.233, cy = 1.55, ch = 1.85;
    kp.forEach((k, i) => {
      const x = 0.6 + i * (cw + gap);
      card(s, x, cy, cw, ch);
      iconDot(s, k.icon, x + 0.25, cy + 0.25, 0.46, NAVY);
      T(s, k.label, { x: x + 0.82, y: cy + 0.3, w: cw - 0.95, h: 0.4, fontSize: 12, bold: true, color: MUTED, valign: "middle" });
      T(s, [{ text: k.value, options: { fontSize: 30, bold: true, color: NAVY } }, { text: " " + k.unit, options: { fontSize: 13, color: MUTED } }],
        { x: x + 0.25, y: cy + 0.82, w: cw - 0.4, h: 0.6, valign: "bottom" });
      T(s, k.sub, { x: x + 0.25, y: cy + 1.45, w: cw - 0.4, h: 0.3, fontSize: 10.5, color: MUTED });
    });
    // 핵심 메시지 (데이터 기반 자동 문구)
    const over = Y.filter((y) => y.rate > 1).map((y) => y.year % 100 + "년");
    const under = Y.filter((y) => y.rate <= 1).map((y) => y.year % 100 + "년");
    const maxO = Y.reduce((a, b) => (b.diff > a.diff ? b : a));
    const maxU = Y.reduce((a, b) => (b.diff < a.diff ? b : a));
    const itemNames = ["기본급+제수당", "상여금", "퇴직급여", "4대보험", "복리후생비"];
    const itemDiff = TOT.items.map((it, k) => ({ n: itemNames[k], d: it.actual - it.plan })).sort((a, b) => Math.abs(b.d) - Math.abs(a.d));
    const mainEff = Math.abs(TOT.eff_unit) >= Math.abs(TOT.eff_head) ? "1인당 단가" : "인원";
    const msgs = [
      { icon: ic.chart, head: "연도별 집행", body: `계획 초과 ${over.join("·") || "없음"} / 미달 ${under.join("·") || "없음"} — 최대 초과 ${maxO.year}년 ${SM(maxO.diff)}백만원(${P1(maxO.rate)}), 최대 미달 ${maxU.year}년 ${SM(maxU.diff)}백만원(${P1(maxU.rate)})` },
      { icon: ic.scale, head: "차이 원인", body: `5개년 차이 ${SM(TOT.diff)}백만원 = 인원 효과 ${SM(TOT.eff_head)} + 단가 효과 ${SM(TOT.eff_unit)} → 차이는 주로 ${mainEff}에서 발생, 항목별로는 ${itemDiff[0].n}(${SM(itemDiff[0].d)})·${itemDiff[1].n}(${SM(itemDiff[1].d)}) 순` },
      { icon: ic.users, head: "인원 변동", body: `입사 ${TOT.hire_a}명(계획 ${TOT.hire_p}, ${SN(TOT.hire_a - TOT.hire_p)}) · 퇴사 ${TOT.exit_a}명(계획 ${TOT.exit_p}, ${SN(TOT.exit_a - TOT.exit_p)}) · 휴직 ${TOT.leave_a}명(계획 ${TOT.leave_p}, ${SN(TOT.leave_a - TOT.leave_p)})${TOT.exit_a > TOT.exit_p ? " — 퇴사가 계획보다 많아 충원 부담 증가" : ""}` },
    ];
    msgs.forEach((m, i) => {
      const y = 3.75 + i * 0.95;
      card(s, 0.6, y, 12.13, 0.8);
      iconDot(s, m.icon, 0.82, y + 0.16, 0.48, TEAL);
      T(s, m.head, { x: 1.5, y: y + 0.08, w: 1.6, h: 0.64, fontSize: 15, bold: true, color: NAVY, valign: "middle" });
      T(s, m.body, { x: 3.1, y: y + 0.08, w: 9.45, h: 0.64, fontSize: 14, color: INK, valign: "middle" });
    });
    sampleNote(s);
    s.addNotes(`[보고 요약] 5개년 계획(기간 안분) ${M(TOT.plan)}백만원 대비 실제 ${M(TOT.actual)}백만원, 누적 집행률 ${P1(TOT.rate)}. 차이 ${SM(TOT.diff)}백만원 중 인원 효과 ${SM(TOT.eff_head)}, 단가 효과 ${SM(TOT.eff_unit)}백만원.`);
  }

  // =========================================================
  // 3. 연도별 계획 vs 실적
  // =========================================================
  pres.addSection({ title: "인건비 분석" });
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT", sectionTitle: "인건비 분석" });
    kicker(s, "01", "인건비 총괄");
    s.addText("연도별 인건비 — 계획 대비 실제 지급액", { placeholder: "title" });
    T(s, "단위: 백만원  |  계획 = 연간 계획 × 경과율 (진행 연도 안분)", { x: 0.6, y: 1.35, w: 7.6, h: 0.3, fontSize: 11, color: MUTED });
    s.addChart(pres.charts.BAR, [
      { name: "계획", labels, values: Y.map((y) => Math.round(y.plan / 1e6)) },
      { name: "실적", labels, values: Y.map((y) => Math.round(y.actual / 1e6)) },
    ], chartBase({ x: 0.5, y: 1.7, w: 7.8, h: 4.85, barDir: "col", barGrouping: "clustered", barGapWidthPct: 70,
      chartColors: [C_PLAN, C_ACT], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0",
      valAxisLabelFormatCode: "#,##0", valAxisMinVal: 0 }));
    const rows = [[th("연도"), th("차이(백만원)"), th("집행률")]];
    Y.forEach((y) => rows.push([td(YL(y) + (y.elapsed < 0.9999 ? "*" : ""), { align: "center", bold: true }),
      td(SM(y.diff), { color: y.diff < 0 ? "B4382F" : INK }), td(P1(y.rate), { bold: true })]));
    rows.push([td("5개년", { align: "center", bold: true, fill: { color: LIGHT_BG } }),
      td(SM(TOT.diff), { bold: true, fill: { color: LIGHT_BG }, color: TOT.diff < 0 ? "B4382F" : INK }),
      td(P1(TOT.rate), { bold: true, fill: { color: LIGHT_BG } })]);
    s.addTable(rows, Object.assign(tableStyle(), { x: 8.75, y: 1.75, w: 3.98, colW: [1.18, 1.5, 1.3], rowH: 0.42, fontSize: 13 }));
    card(s, 8.75, 4.95, 3.98, 1.45, LIGHT_BG, false);
    T(s, inProgress
      ? [{ text: `* 2026년 진행 현황`, options: { bold: true, color: NAVY, breakLine: true } },
         { text: `연간 계획 ${M(LAST.plan_annual)}백만원 중 ${asofTxt(LAST.asof)}까지 ${M(LAST.actual)}백만원 지급 (연간 대비 ${P1(LAST.progress)})` }]
      : [{ text: "5개년 실적 전년비", options: { bold: true, color: NAVY, breakLine: true } }, { text: Y.slice(1).map((y) => `${y.year % 100}년 ${P1(y.yoy)}`).join(" · ") }],
      { x: 8.95, y: 5.08, w: 3.6, h: 1.2, fontSize: 12.5, lineSpacingMultiple: 1.15 });
    sampleNote(s);
    s.addNotes("[연도별 총괄] 막대는 연도별 계획(틸)과 실제 지급액(네이비). 2026년은 집계 기준일까지 경과율로 계획을 안분해 비교했습니다.");
  }

  // =========================================================
  // 4. 차이 원인 분석
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT_LIGHT", sectionTitle: "인건비 분석" });
    kicker(s, "02", "차이 원인 분석");
    s.addText("계획 대비 차이 — 인원 효과 vs 1인당 단가 효과", { placeholder: "title" });
    card(s, 0.6, 1.45, 7.55, 5.05);
    T(s, "연도별 차이 분해 (백만원)", { x: 0.85, y: 1.6, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    s.addChart(pres.charts.BAR, [
      { name: "인원 효과", labels, values: Y.map((y) => Math.round(y.eff_head / 1e6)) },
      { name: "단가 효과", labels, values: Y.map((y) => Math.round(y.eff_unit / 1e6)) },
    ], chartBase({ x: 0.75, y: 1.95, w: 7.25, h: 4.45, barDir: "col", barGrouping: "clustered", barGapWidthPct: 70,
      chartColors: [C_ACT, C_AMBER], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "+#,##0;-#,##0;0",
      valAxisLabelFormatCode: "#,##0", catAxisLabelPos: "low" }));
    // 오른쪽: 읽는 법 + 표
    card(s, 8.45, 1.45, 4.28, 1.75);
    s.addImage({ data: ic.info, x: 8.65, y: 1.62, w: 0.3, h: 0.3 });
    T(s, "읽는 법", { x: 9.05, y: 1.6, w: 3, h: 0.35, fontSize: 13, bold: true, color: NAVY, valign: "middle" });
    T(s, [
      { text: "인원 효과", options: { bold: true, color: C_ACT, breakLine: true } }, { text: "(실제 − 계획 평균인원) × 계획 1인당", options: { breakLine: true } },
      { text: "단가 효과", options: { bold: true, color: "B07415", breakLine: true } }, { text: "(실제 − 계획 1인당) × 실제 평균인원" },
    ], { x: 8.65, y: 2.0, w: 3.95, h: 1.12, fontSize: 11.5, lineSpacingMultiple: 1.1 });
    const rows = [[th("연도"), th("인원 효과"), th("단가 효과"), th("총 차이")]];
    Y.forEach((y) => rows.push([td(YL(y), { align: "center", bold: true }), td(SM(y.eff_head)), td(SM(y.eff_unit)), td(SM(y.diff), { bold: true })]));
    rows.push([td("5개년", { align: "center", bold: true, fill: { color: LIGHT_BG } }), td(SM(TOT.eff_head), { bold: true, fill: { color: LIGHT_BG } }),
      td(SM(TOT.eff_unit), { bold: true, fill: { color: LIGHT_BG } }), td(SM(TOT.diff), { bold: true, fill: { color: LIGHT_BG } })]);
    s.addTable(rows, Object.assign(tableStyle(), { x: 8.45, y: 3.4, w: 4.28, colW: [0.98, 1.1, 1.1, 1.1], rowH: 0.36, fontSize: 11.5, fill: { color: WHITE } }));
    T(s, "단위: 백만원", { x: 8.45, y: 6.0, w: 4.28, h: 0.3, fontSize: 10, color: MUTED, align: "right" });
    sampleNote(s);
    s.addNotes(`[차이 원인] 총 차이를 인원 수 차이와 1인당 지급액 차이로 나눈 결과입니다. 5개년 누계 인원 효과 ${SM(TOT.eff_head)}, 단가 효과 ${SM(TOT.eff_unit)}백만원.`);
  }

  // =========================================================
  // 5. 항목별
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT", sectionTitle: "인건비 분석" });
    kicker(s, "03", "항목별 분석");
    s.addText("항목별 실제 지급액 구성과 계획 대비 집행률", { placeholder: "title" });
    const names = ["기본급+제수당", "상여금", "퇴직급여", "4대보험", "복리후생비"];
    T(s, "항목별 실제 지급액 (백만원)", { x: 0.6, y: 1.4, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    s.addChart(pres.charts.BAR, names.map((n, k) => ({ name: n, labels, values: Y.map((y) => Math.round(y.items[k].actual / 1e6)) })),
      chartBase({ x: 0.5, y: 1.75, w: 6.3, h: 4.75, barDir: "col", barGrouping: "stacked", barGapWidthPct: 55,
        chartColors: [C_ACT, C_PLAN, C_AMBER, C_VIOLET, C_LIME], showValue: false, valAxisLabelFormatCode: "#,##0", legendFontSize: 10.5 }));
    T(s, "항목별 집행률 (%, 실제 ÷ 계획)", { x: 7.15, y: 1.4, w: 5.5, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    const hi = (r) => (r > 1.05 ? "FCEFDD" : r < 0.95 && r > 0 ? "E3ECF6" : WHITE);
    const rows = [[th("항목", { align: "left" }), ...Y.map((y) => th(`${y.year % 100}년`)), th("5개년")]];
    names.forEach((n, k) => rows.push([td(n, { align: "left", bold: true }),
      ...Y.map((y) => td((y.items[k].rate * 100).toFixed(1), { fill: { color: hi(y.items[k].rate) } })),
      td((TOT.items[k].rate * 100).toFixed(1), { bold: true, fill: { color: hi(TOT.items[k].rate) } })]));
    rows.push([td("합계*", { align: "left", bold: true, fill: { color: LIGHT_BG } }),
      ...Y.map((y) => td((y.rate * 100).toFixed(1), { bold: true, fill: { color: LIGHT_BG } })), td((TOT.rate * 100).toFixed(1), { bold: true, fill: { color: LIGHT_BG } })]);
    s.addTable(rows, Object.assign(tableStyle(), { x: 7.15, y: 1.8, w: 5.58, colW: [1.5, 0.68, 0.68, 0.68, 0.68, 0.68, 0.68], rowH: 0.44, fontSize: 11 }));
    s.addShape(pres.shapes.RECTANGLE, { x: 7.17, y: 5.05, w: 0.22, h: 0.18, fill: { color: "FCEFDD" }, line: { color: "E0C9A6", width: 0.5 } });
    T(s, "105% 초과", { x: 7.45, y: 5.0, w: 1.2, h: 0.28, fontSize: 10.5, color: MUTED, valign: "middle" });
    s.addShape(pres.shapes.RECTANGLE, { x: 8.7, y: 5.05, w: 0.22, h: 0.18, fill: { color: "E3ECF6" }, line: { color: "B9C9DD", width: 0.5 } });
    T(s, "95% 미만", { x: 8.98, y: 5.0, w: 1.2, h: 0.28, fontSize: 10.5, color: MUTED, valign: "middle" });
    T(s, "* 합계는 예산 조정액 포함 총괄 기준", { x: 10.2, y: 5.0, w: 2.55, h: 0.28, fontSize: 10, color: MUTED, align: "right", valign: "middle" });
    const bonusRates = Y.map((y) => y.items[1].rate);
    card(s, 7.15, 5.45, 5.58, 1.05, LIGHT_BG, false);
    T(s, [{ text: "변동 폭이 가장 큰 항목: ", options: { bold: true, color: NAVY } },
      { text: `상여금 ${P1(Math.min(...bonusRates))} ~ ${P1(Math.max(...bonusRates))} — 성과급 재원이 경영실적에 따라 크게 달라짐` }],
      { x: 7.35, y: 5.55, w: 5.2, h: 0.85, fontSize: 12.5, valign: "middle" });
    sampleNote(s);
    s.addNotes("[항목별] 왼쪽은 연도별 실제 지급액 구성, 오른쪽은 항목별 집행률입니다. 105% 초과와 95% 미만 칸을 표시했습니다.");
  }

  // =========================================================
  // 6. 인원 — 입사·퇴사
  // =========================================================
  pres.addSection({ title: "인원 분석" });
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT_LIGHT", sectionTitle: "인원 분석" });
    kicker(s, "04", "인원 계획 대비 실적");
    s.addText("입사 · 퇴사 — 계획 대비 실적", { placeholder: "title" });
    const two = [["입사 (명)", "hire_p", "hire_a"], ["퇴사 (명)", "exit_p", "exit_a"]];
    two.forEach(([ttl, kp, ka], i) => {
      const x = 0.6 + i * 6.18;
      card(s, x, 1.45, 5.95, 3.85);
      T(s, ttl, { x: x + 0.25, y: 1.58, w: 4, h: 0.35, fontSize: 13, bold: true, color: NAVY });
      s.addChart(pres.charts.BAR, [
        { name: "계획", labels, values: Y.map((y) => y[kp]) },
        { name: "실적", labels, values: Y.map((y) => y[ka]) },
      ], chartBase({ x: x + 0.1, y: 1.9, w: 5.75, h: 3.3, barDir: "col", barGrouping: "clustered", barGapWidthPct: 70,
        chartColors: [C_PLAN, C_ACT], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0",
        valAxisLabelFormatCode: "0", valAxisMinVal: 0 }));
    });
    const stats = [
      { icon: ic.userPlus, label: "입사 (5개년)", v: `${TOT.hire_a}명`, sub: `계획 ${TOT.hire_p}명 · 달성률 ${P1(TOT.hire_a / TOT.hire_p)}` },
      { icon: ic.userMinus, label: "퇴사 (5개년)", v: `${TOT.exit_a}명`, sub: `계획 ${TOT.exit_p}명 · ${SN(TOT.exit_a - TOT.exit_p)}명` },
      { icon: ic.pause, label: "휴직 (5개년, 연인원)", v: `${TOT.leave_a}명`, sub: `계획 ${TOT.leave_p}명 · ${SN(TOT.leave_a - TOT.leave_p)}명` },
      { icon: ic.users, label: `기말 인원 (${LAST.year}년)`, v: `${LAST.end_a}명`, sub: `계획 ${LAST.end_p}명 · ${SN(LAST.end_d)}명` },
    ];
    stats.forEach((k, i) => {
      const x = 0.6 + i * 3.1;
      card(s, x, 5.5, 2.93, 1.05);
      iconDot(s, k.icon, x + 0.2, 5.72, 0.6, i === 0 ? TEAL : NAVY);
      T(s, k.label, { x: x + 0.95, y: 5.6, w: 1.9, h: 0.28, fontSize: 11, bold: true, color: MUTED });
      T(s, k.v, { x: x + 0.95, y: 5.86, w: 1.9, h: 0.38, fontSize: 19, bold: true, color: NAVY });
      T(s, k.sub, { x: x + 0.95, y: 6.24, w: 1.95, h: 0.26, fontSize: 10, color: MUTED });
    });
    s.addNotes(`[입사·퇴사] 5개년 입사 ${TOT.hire_a}명(계획 ${TOT.hire_p}), 퇴사 ${TOT.exit_a}명(계획 ${TOT.exit_p}), 휴직 ${TOT.leave_a}명(계획 ${TOT.leave_p}). ${inProgress ? "2026년 계획은 연간, 실적은 기준일까지입니다." : ""}`);
  }

  // =========================================================
  // 7. 인원 추이
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT", sectionTitle: "인원 분석" });
    kicker(s, "05", "인원 현황 추이");
    s.addText("기말 인원 추이와 연도별 인원 변동", { placeholder: "title" });
    T(s, "기말 인원 — 계획 vs 실적 (명)", { x: 0.6, y: 1.4, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    const allEnd = Y.flatMap((y) => [y.end_p, y.end_a]);
    s.addChart(pres.charts.LINE, [
      { name: "계획", labels, values: Y.map((y) => y.end_p) },
      { name: "실적", labels, values: Y.map((y) => y.end_a) },
    ], chartBase({ x: 0.5, y: 1.75, w: 5.9, h: 4.7, chartColors: [C_PLAN, C_ACT], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 9,
      showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0", valAxisLabelFormatCode: "0",
      valAxisMinVal: Math.floor((Math.min(...allEnd) - 8) / 5) * 5, valAxisMaxVal: Math.ceil((Math.max(...allEnd) + 5) / 5) * 5 }));
    T(s, "연도별 인원 변동 (실적)", { x: 6.85, y: 1.4, w: 5.5, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    const rows = [[th("연도"), th("기초"), th("입사"), th("퇴사"), th("휴직"), th("기말"), th("평균\n(FTE)"), th("퇴사율")]];
    Y.forEach((y) => rows.push([td(YL(y), { align: "center", bold: true }), td(y.base_a), td(y.hire_a), td(y.exit_a), td(y.leave_a),
      td(y.end_a, { bold: true }), td(y.avg_a.toFixed(1)), td(P1(y.exit_rate))]));
    s.addTable(rows, Object.assign(tableStyle(), { x: 6.85, y: 1.8, w: 5.88, colW: [0.9, 0.66, 0.66, 0.66, 0.66, 0.66, 0.84, 0.84], rowH: 0.42, fontSize: 11.5 }));
    const FULL = Y.filter((y) => y.elapsed >= 0.9999); const avgExit = FULL.reduce((a, y) => a + y.exit_rate, 0) / FULL.length;
    card(s, 6.85, 4.85, 5.88, 1.6, LIGHT_BG, false);
    T(s, [
      { text: "읽을 거리", options: { bold: true, color: NAVY, breakLine: true } },
      { text: `· 마감 연도(${FULL[0].year % 100}~${FULL[FULL.length - 1].year % 100}년) 평균 퇴사율 ${P1(avgExit)} — 퇴사 계획 산정 기준값으로 활용`, options: { breakLine: true } },
      { text: `· 기말 인원 ${Y[0].base_a}명 → ${LAST.end_a}명 (${SN(LAST.end_a - Y[0].base_a)}명), 평균 인원은 연중 재직일수 기준(FTE)` },
    ], { x: 7.05, y: 4.97, w: 5.5, h: 1.4, fontSize: 12.5, lineSpacingMultiple: 1.2 });
    s.addNotes("[인원 추이] 기초+입사−퇴사=기말 검증을 연도별 지급명단에서 자동 확인합니다. 평균 인원은 재직일수 기준 환산 인원입니다.");
  }

  // =========================================================
  // 8. 구분별 지급액
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT_LIGHT", sectionTitle: "인원 분석" });
    kicker(s, "06", "인원 구분별 반영 내역");
    s.addText("입사 · 퇴사 · 휴직이 인건비에 반영된 내역", { placeholder: "title" });
    card(s, 0.6, 1.45, 6.6, 5.05);
    T(s, "인원 구분별 실제 지급액 (백만원)", { x: 0.85, y: 1.58, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    const cn = ["재직", "입사", "퇴사", "휴직", "정산"];
    s.addChart(pres.charts.BAR, cn.map((n, k) => ({ name: n, labels, values: Y.map((y) => Math.round(y.cats[k].amt / 1e6)) })),
      chartBase({ x: 0.7, y: 1.95, w: 6.4, h: 4.45, barDir: "col", barGrouping: "stacked", barGapWidthPct: 55,
        chartColors: [C_ACT, C_PLAN, C_AMBER, C_VIOLET, C_LIME], showValue: false, valAxisLabelFormatCode: "#,##0" }));
    const desc = [
      { icon: ic.userPlus, c: C_PLAN, n: "입사자", k: 1, how: "입사일부터 지급 · 평균 인원에는 재직 기간만큼만 반영" },
      { icon: ic.userMinus, c: C_AMBER, n: "퇴사자 (입사·퇴사 포함)", k: 2, how: "퇴사일까지 지급 + 퇴직급여 (1년 미만 제외)" },
      { icon: ic.pause, c: C_VIOLET, n: "휴직자", k: 3, how: "무급 휴직기간은 지급액에서 제외" },
      { icon: ic.receipt, c: C_LIME, n: "정산 (전년 퇴사자)", k: 4, how: "재직일 없이 사후 지급된 성과급·퇴직급여" },
    ];
    desc.forEach((d, i) => {
      const y = 1.45 + i * 1.29;
      card(s, 7.45, y, 5.28, 1.14);
      iconDot(s, d.icon, 7.65, y + 0.28, 0.58, d.c);
      T(s, d.n, { x: 8.42, y: y + 0.12, w: 2.6, h: 0.32, fontSize: 13, bold: true, color: NAVY });
      T(s, [{ text: `${TOT.cats[d.k].n}명`, options: { bold: true } }, { text: `  ·  ${M(TOT.cats[d.k].amt)}백만원`, options: { color: MUTED } }],
        { x: 10.65, y: y + 0.12, w: 1.95, h: 0.32, fontSize: 12, align: "right" });
      T(s, d.how, { x: 8.42, y: y + 0.5, w: 4.2, h: 0.5, fontSize: 12, color: INK });
    });
    T(s, `5개년 연인원 기준 · 재직 포함 합계 = 실제 지급액 ${M(TOT.actual)}백만원`, { x: 7.45, y: 6.62, w: 5.28, h: 0.3, fontSize: 10, color: MUTED, align: "right" });
    s.addNotes("[구분별] 지급명단의 입사일·퇴사일·휴직일로 구분을 자동 판정하고, 구분별 지급액 합계가 실제 지급액과 일치하는지 엑셀에서 검증합니다.");
  }

  // =========================================================
  // 9. 1인당 인건비 · 평균 인원
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT", sectionTitle: "인원 분석" });
    kicker(s, "07", "1인당 인건비");
    s.addText("1인당 인건비와 평균 인원 — 계획 vs 실적", { placeholder: "title" });
    const per = Y.flatMap((y) => [y.per_p, y.per_a]).map((v) => v / 1e6);
    T(s, "1인당 인건비 (연환산, 백만원)", { x: 0.6, y: 1.4, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    s.addChart(pres.charts.LINE, [
      { name: "계획", labels, values: Y.map((y) => +(y.per_p / 1e6).toFixed(1)) },
      { name: "실적", labels, values: Y.map((y) => +(y.per_a / 1e6).toFixed(1)) },
    ], chartBase({ x: 0.5, y: 1.75, w: 6.0, h: 4.3, chartColors: [C_PLAN, C_ACT], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 9,
      showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0.0", valAxisLabelFormatCode: "0",
      valAxisMinVal: Math.floor((Math.min(...per) - 6) / 5) * 5, valAxisMaxVal: Math.ceil((Math.max(...per) + 3) / 5) * 5 }));
    T(s, "평균 인원 (명, 재직일수 기준)", { x: 6.85, y: 1.4, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    s.addChart(pres.charts.BAR, [
      { name: "계획", labels, values: Y.map((y) => +y.avg_p.toFixed(1)) },
      { name: "실적", labels, values: Y.map((y) => +y.avg_a.toFixed(1)) },
    ], chartBase({ x: 6.75, y: 1.75, w: 6.0, h: 4.3, barDir: "col", barGrouping: "clustered", barGapWidthPct: 70,
      chartColors: [C_PLAN, C_ACT], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", valAxisLabelFormatCode: "0", valAxisMinVal: 0 }));
    T(s, "1인당 인건비 = 실제 지급액 ÷ 평균 인원(FTE). 진행 연도는 경과율로 나눠 연간 기준으로 환산했습니다. 신규 입사자 비중·상여 지급 시점에 따라 변동합니다.",
      { x: 0.6, y: 6.15, w: 12.1, h: 0.4, fontSize: 11.5, color: MUTED });
    sampleNote(s, 0.6, 6.6);
    s.addNotes("[1인당] 1인당 인건비가 계획보다 낮으면 단가 효과가 음(−)으로 나타납니다. 평균 인원은 연중 입·퇴사자의 재직기간을 반영한 환산 인원입니다.");
  }

  // =========================================================
  // 10. 2026년 진행 현황
  // =========================================================
  pres.addSection({ title: "현황 및 시사점" });
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT_LIGHT", sectionTitle: "현황 및 시사점" });
    kicker(s, "08", `${LAST.year}년 현황`);
    s.addText(`${LAST.year}년 인건비 진행 현황${inProgress ? ` (${asofTxt(LAST.asof)} 기준)` : ""}`, { placeholder: "title" });
    const remain = LAST.plan_annual * (1 - LAST.elapsed);
    const fc = LAST.actual + remain;
    const kp = [
      { label: "연간 계획", v: M(LAST.plan_annual), u: "백만원", sub: `계획 인상률 ${LAST.raise_p != null ? P1(LAST.raise_p) : "-"} · 상여율 ${P1(LAST.bonus_rate_p)}` },
      { label: inProgress ? "기준일까지 실제 지급" : "실제 지급액", v: M(LAST.actual), u: "백만원", sub: `연간 계획 대비 ${P1(LAST.progress)}` },
      { label: "기간 안분 대비 집행률", v: P1(LAST.rate).replace("%", ""), u: "%", sub: `안분 계획 ${M(LAST.plan)}백만원 · 경과율 ${P1(LAST.elapsed)}` },
      { label: "연말 예상 (잔여 계획 가정)", v: M(fc), u: "백만원", sub: `연간 계획 대비 ${P1(fc / LAST.plan_annual)} · 잔여 ${M(remain)}백만원` },
    ];
    kp.forEach((k, i) => {
      const x = 0.6 + i * 3.08;
      card(s, x, 1.45, 2.9, 1.6);
      T(s, k.label, { x: x + 0.25, y: 1.6, w: 2.5, h: 0.3, fontSize: 12, bold: true, color: MUTED });
      T(s, [{ text: k.v, options: { fontSize: 28, bold: true, color: i === 3 ? TEAL : NAVY } }, { text: " " + k.u, options: { fontSize: 12, color: MUTED } }],
        { x: x + 0.25, y: 1.95, w: 2.55, h: 0.55, valign: "bottom" });
      T(s, k.sub, { x: x + 0.25, y: 2.6, w: 2.6, h: 0.3, fontSize: 10, color: MUTED });
    });
    card(s, 0.6, 3.3, 6.6, 3.2);
    T(s, `${LAST.year}년 항목별 집행률 (안분 계획 대비)`, { x: 0.85, y: 3.42, w: 6, h: 0.35, fontSize: 13, bold: true, color: NAVY });
    s.addChart(pres.charts.BAR, [{ name: "집행률", labels: LAST.items.map((it) => it.name), values: LAST.items.map((it) => +(it.rate * 100).toFixed(1)) }],
      chartBase({ x: 0.75, y: 3.78, w: 6.3, h: 2.65, barDir: "bar", barGapWidthPct: 45, chartColors: [C_ACT], showLegend: false,
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"', valAxisLabelFormatCode: '0"%"', valAxisMinVal: 0, valAxisMaxVal: 120,
        valAxisMajorUnit: 20, catAxisOrientation: "maxMin" }));
    const bonus = LAST.items[1];
    const notes = [];
    if (inProgress && bonus.rate < 0.8) notes.push(`상여금 집행률 ${P1(bonus.rate)} — 연말(12월) 성과급이 기준일 이후 지급 예정인지 12월 마감 후 재확인`);
    notes.push(`입사 ${LAST.hire_a}명 (계획 ${LAST.hire_p}명) · 퇴사 ${LAST.exit_a}명 (계획 ${LAST.exit_p}명) · 휴직 ${LAST.leave_a}명`);
    notes.push(`1인당 인건비(연환산) ${(LAST.per_a / 1e6).toFixed(1)}백만원 — 계획 ${(LAST.per_p / 1e6).toFixed(1)}백만원 대비 ${P1(LAST.per_a / LAST.per_p)}`);
    notes.push(`연말 예상은 기준일 실적에 남은 기간의 계획(연간 계획 × 미경과율)을 더한 값`);
    card(s, 7.45, 3.3, 5.28, 3.2);
    s.addImage({ data: ic.searchT, x: 7.68, y: 3.47, w: 0.32, h: 0.32 });
    T(s, "점검 포인트", { x: 8.1, y: 3.45, w: 3, h: 0.36, fontSize: 13, bold: true, color: NAVY, valign: "middle" });
    T(s, notes.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < notes.length - 1, paraSpaceAfter: 6 } })),
      { x: 7.68, y: 3.92, w: 4.85, h: 2.5, fontSize: 12.5, lineSpacingMultiple: 1.1 });
    s.addNotes(`[${LAST.year}년 현황] 연간 계획 ${M(LAST.plan_annual)}백만원, 기준일까지 ${M(LAST.actual)}백만원 지급(${P1(LAST.progress)}). 연말 예상 ${M(fc)}백만원.`);
  }

  // =========================================================
  // 11. 시사점 및 향후 조치
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT", sectionTitle: "현황 및 시사점" });
    kicker(s, "09", "시사점 및 향후 조치");
    s.addText("2027년 인건비 계획 수립을 위한 개선 방향", { placeholder: "title" });
    const FULL = Y.filter((y) => y.elapsed >= 0.9999); const avgExit = FULL.reduce((a, y) => a + y.exit_rate, 0) / FULL.length;
    const bonusRates = Y.map((y) => y.items[1].rate);
    const acts = [
      { icon: ic.users, h: "인원 계획 정확도 제고", b: `5개년 퇴사 ${TOT.exit_a}명으로 계획(${TOT.exit_p}명) 대비 ${SN(TOT.exit_a - TOT.exit_p)}명. 마감 연도 평균 퇴사율 ${P1(avgExit)}를 퇴사 계획 산정 기준으로 반영하고, 충원 시점을 분기별로 계획` },
      { icon: ic.coins, h: "상여·성과급 재원 분리 관리", b: `상여금 집행률이 연도별 ${P1(Math.min(...bonusRates))}~${P1(Math.max(...bonusRates))}로 변동 폭 최대. 고정 인건비와 성과 연동 재원을 분리해 계획` },
      { icon: ic.pause, h: "휴직 · 대체인력 반영", b: `휴직 실적 ${TOT.leave_a}명(계획 ${TOT.leave_p}명). 휴직 예정 인원·기간과 대체인력 비용을 계획 단계에서 함께 산정` },
      { icon: ic.cal, h: "월별 실적 점검 체계 (안)", b: "급여 마감 후 지급명단 갱신 → 엑셀 대시보드 자동 반영 → 분기별 집행률 보고 (관리 범위 95~105% 제안)" },
    ];
    acts.forEach((a, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = 0.6 + col * 6.2, y = 1.55 + row * 2.5;
      card(s, x, y, 5.93, 2.25, LIGHT_BG, false);
      s.addShape(pres.shapes.OVAL, { x: x + 0.3, y: y + 0.3, w: 0.62, h: 0.62, fill: { color: i === 3 ? LIME : TEAL }, line: { color: i === 3 ? LIME : TEAL } });
      T(s, String(i + 1), { x: x + 0.3, y: y + 0.3, w: 0.62, h: 0.62, fontSize: 20, bold: true, color: WHITE, align: "center", valign: "middle" });
      T(s, a.h, { x: x + 1.12, y: y + 0.33, w: 4.6, h: 0.55, fontSize: 17, bold: true, color: NAVY, valign: "middle" });
      T(s, a.b, { x: x + 1.12, y: y + 0.98, w: 4.6, h: 1.15, fontSize: 13.5, color: INK, lineSpacingMultiple: 1.15 });
    });
    s.addNotes("[시사점] 5개년 실적에서 확인된 편차(퇴사·상여·휴직)를 2027년 계획 수립 기준에 반영하는 방안입니다. 4번 관리 범위는 제안(안)입니다.");
  }

  // =========================================================
  // 12. 참고 — 산정 기준
  // =========================================================
  pres.addSection({ title: "참고" });
  {
    const s = pres.addSlide({ masterName: "SSLM_CONTENT_LIGHT", sectionTitle: "참고" });
    kicker(s, "참고", "산정 기준 및 데이터 출처");
    s.addText("산정 기준 · 데이터 흐름 · 법령 근거", { placeholder: "title" });
    const defs = [
      ["비교 계획", "연간 계획 × 경과율 (진행 중인 연도는 기준일까지 안분)"],
      ["집행률", "실제 지급액 ÷ 비교 계획"],
      ["평균 인원(FTE)", "개인별 재직일수 ÷ 경과일수의 합계"],
      ["기초 / 기말", "1월 1일 재직 / 집계 기준일 재직 (퇴사일 = 최종 근무일)"],
      ["구분 (자동)", "재직 · 입사 · 퇴사 · 입사·퇴사 · 휴직 · 정산(전년 퇴사자 사후 지급)"],
      ["인원 / 단가 효과", "인원차 × 계획 1인당 / 단가차 × 실제 인원 (합 = 총 차이)"],
    ];
    const rows = [[th("항목", { align: "left" }), th("정의", { align: "left" })]];
    defs.forEach(([a, b]) => rows.push([td(a, { align: "left", bold: true, color: NAVY }), td(b, { align: "left" })]));
    s.addTable(rows, Object.assign(tableStyle(), { x: 0.6, y: 1.55, w: 7.0, colW: [1.75, 5.25], rowH: 0.5, fontSize: 12, fill: { color: WHITE } }));
    card(s, 7.9, 1.55, 4.83, 2.35);
    s.addImage({ data: ic.file, x: 8.1, y: 1.72, w: 0.32, h: 0.32 });
    T(s, "데이터 흐름 (엑셀)", { x: 8.52, y: 1.7, w: 4, h: 0.36, fontSize: 13, bold: true, color: NAVY, valign: "middle" });
    T(s, [
      { text: "인건비계획 (계획 인원·단가·요율)", options: { bullet: { type: "number" }, breakLine: true } },
      { text: "2022~2026년 지급명단 (지급 인원 전원)", options: { bullet: { type: "number" }, breakLine: true } },
      { text: "연도별취합 (5개 분석표 자동)", options: { bullet: { type: "number" }, breakLine: true } },
      { text: "대시보드 → 본 보고서", options: { bullet: { type: "number" } } },
    ], { x: 8.12, y: 2.15, w: 4.45, h: 1.65, fontSize: 12.5, paraSpaceAfter: 4 });
    card(s, 7.9, 4.1, 4.83, 2.4);
    s.addImage({ data: ic.gavel, x: 8.1, y: 4.27, w: 0.32, h: 0.32 });
    T(s, "법령 근거 (국가법령정보센터 확인)", { x: 8.52, y: 4.25, w: 4.1, h: 0.36, fontSize: 13, bold: true, color: NAVY, valign: "middle" });
    T(s, [
      { text: "근로자퇴직급여 보장법 제20조① — DC형 부담금: 연간 임금총액의 1/12 이상", options: { bullet: true, breakLine: true } },
      { text: "같은 법 제4조① — 계속근로 1년 미만 퇴직급여 적용 제외", options: { bullet: true, breakLine: true } },
      { text: "4대보험 사업주 부담률: 연도별 고시 확인 후 회사 실제 요율 입력", options: { bullet: true } },
    ], { x: 8.12, y: 4.7, w: 4.45, h: 1.7, fontSize: 11.5, paraSpaceAfter: 4, lineSpacingMultiple: 1.05 });
    T(s, `기준 파일: ${D.source}  |  법령 확인: 2026.11.`, { x: 0.6, y: 5.25, w: 7.0, h: 0.3, fontSize: 10.5, color: MUTED });
    sampleNote(s, 0.6, 5.6);
    s.addNotes("[참고] 용어 정의와 엑셀 데이터 흐름, 퇴직급여 적립률의 법령 근거입니다.");
  }

  // =========================================================
  // 13. 마무리
  // =========================================================
  {
    const s = pres.addSlide({ masterName: "SSLM_DARK", sectionTitle: "참고" });
    addMembraneMotif(s, W - 1.7, 1.4, 1.1, TEAL, 28, 4, 0.26);
    addMembraneMotif(s, 1.4, H - 1.3, 0.8, LIME, 20, 3, 0.2);
    s.addImage({ data: ic.leaf, x: W / 2 - 0.35, y: 2.35, w: 0.7, h: 0.7 });
    T(s, "감사합니다", { x: 0, y: 3.2, w: W, h: 0.9, align: "center", fontSize: 36, bold: true, color: WHITE });
    T(s, `경영지원 ${AUTHOR}  ·  인건비 계획 대비 실적 분석 (2022~2026)`, { x: 0, y: 4.15, w: W, h: 0.45, align: "center", fontSize: 14, color: "B9C6CE" });
    T(s, `에스에스엘엠(주) · SSLM Co., Ltd.   |   작성·수정: ${AUTHOR}   |   ${COPY}`, { x: 0, y: H - 0.7, w: W, h: 0.35, align: "center", fontSize: 10, color: "6F7E89" });
    s.addNotes("질의응답");
  }

  await pres.writeFile({ fileName: OUT_PATH });
  if (THEME_HELPER) {
    const { applyTheme } = require(THEME_HELPER);
    await applyTheme(OUT_PATH, {
      name: "SSLM",
      colors: { dk1: INK, lt1: WHITE, dk2: NAVY, lt2: LIGHT_BG, accent1: C_ACT, accent2: C_PLAN, accent3: C_AMBER,
        accent4: C_VIOLET, accent5: C_LIME, accent6: TEAL, hlink: "1F5FA8", folHlink: MUTED },
    });
  }
  console.log("saved", OUT_PATH);
})().catch((e) => { console.error(e); process.exit(1); });
