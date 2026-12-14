// 솥밥 카테고리 검토 보고 PPT 생성 스크립트. 양식 도우미는 3C분석/scripts/build_strategy_deck_v6.js(사용자 전략안 양식)에서 가져옴.
// 실행: NODE_PATH=<pptxgenjs node_modules> node build_sotbap_deck.js <출력.pptx> [apply_theme.js 경로]
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "05_솥밥카테고리_검토보고.pptx";
const THEME_JS = process.argv[3];

const F = "맑은 고딕";
const NAVY = "1F3864";   // 헤더 박스, 표 머리
const BANNER = "002060"; // 하단 배너
const BLUE = "0B5CAB";
const RED = "C00000";
const GRAY = "F2F2F2";
const MID = "595959";
const BLACK = "000000";
const WHITE = "FFFFFF";

const THEME = {
  name: "Amoje Strategy",
  headFontFace: F,
  bodyFontFace: F,
  colors: {
    dk1: BLACK, lt1: WHITE, dk2: NAVY, lt2: GRAY,
    accent1: NAVY, accent2: BLUE, accent3: RED, accent4: BANNER, accent5: MID, accent6: "A6A6A6",
    hlink: BLUE, folHlink: "7030A0",
  },
};

const pres = new pptxgen();
pres.defineLayout({ name: "AMOJE", width: 10.83, height: 7.5 });
pres.layout = "AMOJE";
pres.theme = { headFontFace: F, bodyFontFace: F };
pres.title = "솥밥 카테고리 검토 보고";
pres.author = "아모제 퓨처랩";

const SN = { x: 5.12, y: 7.12, w: 0.6, h: 0.25, fontFace: F, fontSize: 9, bold: true, color: BLACK, align: "center" };

pres.defineSlideMaster({
  title: "COVER",
  background: { color: WHITE },
  objects: [],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: WHITE },
  margin: [0.3, 0.3, 0.5, 0.3],
  objects: [
    { line: { x: 0.3, y: 0.8, w: 10.23, h: 0, line: { color: BLACK, width: 1.5 } } },
    {
      placeholder: {
        options: { name: "title", type: "title", x: 0.4, y: 0.2, w: 10.0, h: 0.55, fontFace: F, fontSize: 24, bold: true, color: BLACK, align: "left", valign: "middle", margin: 0 },
        text: "",
      },
    },
  ],
  slideNumber: SN,
});

// ---------- 공통 도우미 ----------
const L = 0.55, CW = 9.73; // 본문 왼쪽 끝, 본문 폭

function newSlide(title, notes) {
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText(title, { placeholder: "title" });
  if (notes) s.addNotes(notes);
  return s;
}

let headline = function (s, text) {
  s.addText(text, {
    x: 0.4, y: 0.88, w: 10.03, h: 0.8, fontFace: F, fontSize: 14, bold: true, color: BLACK,
    valign: "middle", margin: 0, isTextBox: true, objectName: "headline",
  });
}

function subhead(s, text, x = L, y = 1.74, w = CW) {
  s.addText(text, {
    x, y, w, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: BLACK, align: "center",
    underline: { style: "sng" }, margin: 0, isTextBox: true,
  });
}

let banner = function (s, text) {
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 6.5, w: CW, h: 0.5, fill: { color: BANNER }, line: { color: BANNER }, objectName: "banner" });
  s.addText(text, {
    x: L + 0.15, y: 6.5, w: CW - 0.3, h: 0.5, fontFace: F, fontSize: 14, bold: true, color: WHITE,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });
}

// lines: 문자열 또는 { t, c(색), s(크기), b(글머리), center }
function runs(lines, base = {}) {
  return lines.map((ln, i) => {
    const o = typeof ln === "string" ? { t: ln } : ln;
    const opt = {
      fontFace: F, bold: true, color: o.c || base.color || BLACK, fontSize: o.s || base.fontSize || 11,
      breakLine: i < lines.length - 1,
    };
    if (o.b) { opt.bullet = { code: "002F", indent: 12 }; }
    if (o.after !== undefined) opt.paraSpaceAfter = o.after; else if (base.after !== undefined) opt.paraSpaceAfter = base.after;
    return { text: o.t, options: opt };
  });
}

function textBox(s, x, y, w, h, lines, opt = {}) {
  s.addText(runs(lines, opt), {
    x, y, w, h, fontFace: F, valign: opt.valign || "top", align: opt.align || "left",
    margin: opt.margin !== undefined ? opt.margin : [4, 6, 4, 6], isTextBox: true,
    fill: opt.fill ? { color: opt.fill } : undefined,
    line: opt.border ? { color: opt.border, width: opt.borderW || 0.75 } : undefined,
    lineSpacingMultiple: opt.lsm || 1.0,
    objectName: opt.name,
  });
}

function headerBox(s, x, y, w, h, text, color = NAVY, size = 13) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color }, line: { color } });
  s.addText(text, { x, y, w, h, fontFace: F, fontSize: size, bold: true, color: WHITE, align: "center", valign: "middle", margin: 2, isTextBox: true });
}

function chevron(s, x, y, w, h, text, size = 13.5, color = NAVY) {
  s.addShape(pres.shapes.PENTAGON, { x, y, w, h, fill: { color }, line: { color } });
  s.addText(text, { x, y, w: w - 0.2, h, fontFace: F, fontSize: size, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true });
}

// 표: rows[0]은 머리. cell은 문자열 또는 { t, c, fill, align, colspan, lines }
function table(s, rows, x, y, w, colW, opt = {}) {
  const fs = opt.fontSize || 10.5;
  const body = rows.map((r, ri) => r.map((cell, ci) => {
    const c = typeof cell === "string" ? { t: cell } : cell;
    const isHead = ri === 0;
    const isFirst = ci === 0 && opt.firstCol !== false;
    const o = {
      fontFace: F, bold: true, fontSize: isHead ? (opt.headSize || fs + 0.5) : fs,
      color: isHead ? WHITE : (c.c || BLACK),
      fill: { color: isHead ? (c.fill || NAVY) : (c.fill || (isFirst ? GRAY : WHITE)) },
      align: c.align || (isHead || isFirst || opt.center ? "center" : "left"),
      valign: "middle",
      border: { type: "solid", pt: 0.75, color: BLACK },
      margin: opt.margin || [3, 5, 3, 5],
    };
    if (c.colspan) o.colspan = c.colspan;
    if (c.lines) return { text: runs(c.lines, { fontSize: fs, color: c.c }), options: o };
    return { text: c.t, options: o };
  }));
  s.addTable(body, { x, y, w, colW, rowH: opt.rowH, autoPage: false });
}

// 작은 회색 주석 한 줄
function note(s, text, y, size = 9) {
  s.addText(text, { x: L, y, w: CW, h: 0.26, fontFace: F, fontSize: size, bold: true, color: MID, margin: 0, isTextBox: true, valign: "middle" });
}
const R = (t) => ({ t, c: RED });


// 길이 점검: 헤드라인 두 줄(약 100자), 배너 한 줄(약 46자)
const _hl = headline, _bn = banner;
headline = (s, t) => { if (t.length > 104) console.warn("헤드라인 김", t.length, t.slice(0, 20)); _hl(s, t); };
banner = (s, t) => { if (t.length > 46) console.warn("배너 김", t.length, t.slice(0, 20)); _bn(s, t); };

// 박스 묶음: 머리 + 글머리 본문
function card(s, x, y, w, h, head, lines, color = NAVY, opt = {}) {
  headerBox(s, x, y, w, opt.hh || 0.36, head, color, opt.hs || 11.5);
  textBox(s, x, y + (opt.hh || 0.36), w, h - (opt.hh || 0.36),
    lines.map(t => (typeof t === "string" ? { t, b: opt.bullet !== false, s: opt.size || 10, after: opt.after ?? 3 } : t)),
    { border: opt.border || BLACK, valign: opt.valign || "middle", align: opt.align || "left", margin: [4, 6, 4, 6] });
}


// ================= 솥밥 카테고리 검토 보고 =================
// 원문: 솥밥브랜드조사/20261207/04_솥밥카테고리_검토보고서.md (팩트체크 03, 카피 교정, 메인 확인 반영본)

// ---------- 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("솥밥 카테고리 검토 보고", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("국내외 사업 전개 현황, 수명주기 판단, 아모제 신규 브랜드 적합도", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("2026. 12  아모제 퓨처랩", { x: 1.0, y: 4.35, w: 9.05, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addNotes("원문: 04_솥밥카테고리_검토보고서.md(2026-12-08 최종본). 조사 원본 01을 팩트체크 03(판정 62건)으로 고치고 카피라이터 교정과 메인 확인을 거친 판. 근거 등급: [원문] 페이지 직접 확인, [원문 2차] 정보공개서 재게시 사이트(2026 정보공개서 = 2025년 실적), [검색요약] 검색 결과 요약에서만 확인, [사용자확인], [사용자제공, 오픈업 추정] 실제 매출 아님, [추론] 판단. 검증하지 못한 값은 [ ].");
}

// ---------- 보고 요지 ----------
{
  const s = newSlide("보고 요지", "근거: 2025년 순증가율은 2026 정보공개서 재게시(franchise.manuz.com) [원문 2차]. 새 솥밥 브랜드 3개(누룩 CJ뉴스룸 2025-04-18, 찬장 세계일보 2026-10-25, 열두달화덕 포인트데일리 2026-11-06) [원문]. 결론의 근거는 수명주기 단계 이름이 아니라 대기업 4곳과 본아이에프가 솥밥 중심 브랜드를 운영한다는 사실 [원문]이며, 같은 입찰에서 맞붙는다는 판단은 [추론]. K2 정의는 2026-12-02 3C 시사점 1기 확정안.");
  headline(s, "선두 솥밥 브랜드 평균매출은 한식 중위값의 1.6~1.9배이나, 대기업 4곳과 본아이에프가 컨세션 입지에서 솥밥 브랜드를 운영 중이므로 1기에는 솥밥을 1기 브랜드의 메뉴로 접목해야 함");
  subhead(s, "검토 결론", L, 1.78);
  table(s, [
    ["항목", "판단", "핵심 근거"],
    ["수명주기", "쇠퇴기 아님\n성숙기 초입(추정)", { lines: [
      { t: "성숙 신호: 새 솥밥 브랜드 3개 모두 대기업 직영, 업종전환 판촉, 해외 확장" },
      { t: "반대 근거: 2025년 순증 담솥 +18.9%, 동양솥밥 +30%, 본우리반상 +62.5%", c: RED } ] }],
    ["A안. 솥밥 단독 신규 브랜드", "권하지 않음", "방문 이유를 만들 신규성, 입찰 차별화 부족"],
    ["B안. 1기 브랜드의 솥밥 메뉴", { t: "권함", c: RED }, "K2 대표 메뉴로 방문 이유 확보, 솥밥 업그레이드로 객단가 상승"],
    ["C안. 밥 자체를 내세운 일본식 포맷", "보류, 2기 검토", "일본에는 사례가 있으나 국내 검증 사례 없음"],
  ], L, 2.12, CW, [2.55, 1.75, 5.43], { fontSize: 10, headSize: 10.5, rowH: [0.3, 0.6, 0.38, 0.38, 0.38] });
  subhead(s, "결정 요청", L, 4.38);
  const cw = (CW - 0.3) / 2;
  card(s, L, 4.72, cw, 1.6, "결정 1. B안 반영", [
    "1기 K2(돼지김치찌개, 돼지김치구이, 돼지불고기) 파일럿샵 메뉴에 솥밥 업그레이드 옵션 포함 여부",
    "파일럿샵에서 선택률과 객단가 변화 측정",
  ], RED, { size: 10.5 });
  card(s, L + cw + 0.3, 4.72, cw, 1.6, "결정 2. C안 2기 검토 목록 등재", [
    "쌀 품종 선택, 소량 리필, 마무리 방식을 내세운 포맷을 2기 컨세션 후보로 둘지 여부",
    "공항, 백화점 컨세션에서 먼저 검증하는 포맷",
  ], NAVY, { size: 10.5 });
  banner(s, "솥밥은 1기 브랜드의 메뉴로, 단독 브랜드는 2기에 검토");
}

// ---------- 1. 국내 현황: 연혁 ----------
{
  const s = newSlide("1. 국내 솥밥 사업 전개 현황", "출처: 행복가마솥밥, 담솥, 솔솥 가맹사업 개시일은 점포라인 재게시 [원문 2차]. 본우리반상 2016 출발과 솥밥 반상 2023-11 출시는 아이뉴스24 2026-08-28, 본그룹 보도자료 2024-03-21. 솔솥 41, 59는 데일리한국 2024-04-11(전체 매장). 햇반 솥반 출시 2021-05, 3,000만 개 2025-02-18은 파이낸셜뉴스(뉴스1), 1,000만 개 2023-01은 헤럴드경제 2023-02-19. 솔솥 태국 1호점 2025-05-30은 The Thaiger. 동양솥밥 대만 1호점은 지역내일 2026-08-14. 담솥 업종전환은 이넷뉴스 2026-07-16. 단계 이름은 판단 [추론]. 상세 연혁은 02_국내솥밥_연혁표.html.");
  headline(s, "솥밥은 원조 브랜드, 1인 솥밥 가맹, 가정간편식을 거쳐 일상식에 안착했고 2025년부터 대기업 직영 진입이 시작되었으므로, 대기업과의 경쟁을 전제로 진입 여부를 판단해야 함");
  subhead(s, "국내 솥밥 연혁 (단계 이름은 추정)", L, 1.78);
  const pw = (CW - 0.2) / 3;
  const phases = [
    ["도입기  2016~2020", [
      "2016 본우리반상 반상 브랜드로 출발 (솥밥 반상은 2023-11)",
      "2017-06 행복가마솥밥 가맹사업 개시",
      "2019-08 담솥 가맹사업 개시, 가지솥밥 시그니처",
    ]],
    ["성장기  2021~2024", [
      "2021-05 햇반 솥반 출시",
      "2021-08 솔솥 가맹사업 개시",
      "솔솥 전체 매장 41개(2022) → 59개(2023)",
      "2023-01 햇반 솥반 누적 1,000만 개",
      "2023-11 본우리반상 솥밥 반상 6종 출시",
    ]],
    ["성숙기 초입(추정)  2025~2026", [
      "2025-02 햇반 솥반 누적 3,000만 개",
      "대기업 직영 솥밥 브랜드 3개: 누룩(2025-04), 찬장(2026-10), 열두달화덕(2026-11)",
      "해외 진출: 솔솥 태국(2025-05), 동양솥밥 대만(2025-09~10)",
      "2026-07 담솥 업종전환 판촉(솥밥 머신 무상)",
    ]],
  ];
  phases.forEach((p, i) => {
    const x = L + i * (pw + 0.1);
    chevron(s, x, 2.15, pw, 0.45, p[0], 12, i === 2 ? RED : NAVY);
    textBox(s, x, 2.72, pw, 2.4, p[1].map(t => ({ t, b: true, s: 10.5, after: 6 })), { border: BLACK, valign: "top", margin: [8, 8, 6, 8] });
  });
  textBox(s, L, 5.27, CW, 0.5, [
    { t: "성숙기 초입의 반대 근거: 2025년 가맹점 순증가율 담솥 +18.9%, 동양솥밥 +30%, 본우리반상 +62.5% [원문 2차]", s: 11, c: RED },
  ], { fill: GRAY, valign: "middle", align: "center", margin: [3, 8, 3, 8] });
  note(s, "상세 연혁: 02_국내솥밥_연혁표.html  /  근거 등급과 출처는 노트", 5.92);
  banner(s, "단계 이름은 추정이며 2022~2025 정보공개서로 확정");
}

// ---------- 1. 국내 현황: 브랜드 실적 ----------
{
  const s = newSlide("1. 국내 솥밥 사업 전개 현황", "출처: 2026 정보공개서 재게시(franchise.manuz.com 한식, 2026-12-08 열람) = 2025년 실적 [원문 2차]. 순증가율 = (신규 − 종료 − 해지) ÷ 전년도 말 가맹점 수, 폐점률 = (계약 종료 + 계약 해지) ÷ 전년도 말 가맹점 수. 한식 중위값은 가맹점 10곳 이상 740개 브랜드 기준. 솔솥 6억 6,876만원은 공식 사이트 게시값(부가세 미포함, 2026-12-07 열람, 12-08 사이트 503으로 재대조 못함). 솔솥 매장수 41, 59(전체 매장, 데일리한국), 72(가맹, 창업도 2024-10, 기준 연도 미표기), 64(직영 포함 공식 목록 2026-12-07)는 기준이 달라 추이로 잇지 않음. 2024~2026 국내 매장수 정체로 보임 [추론].");
  headline(s, "선두 1인 솥밥 브랜드 평균매출은 한식 중위값의 1.6~1.9배로 나타났으나 하위 브랜드는 순증 0%, 폐점률 25%로 이탈이 시작되어, 후발 진입은 상위 기준으로 판단해야 함");
  subhead(s, "가맹점 연평균 매출 (억원, 2025년)", L, 1.78, 4.75);
  s.addChart(pres.charts.BAR, [{
    name: "평균매출",
    labels: ["솔솥*", "담솥", "동양솥밥", "본우리반상", "솥밥예찬", "한식 중위값"],
    values: [6.69, 5.7, 5.5, 4.85, 4.85, 3.5],
  }], {
    x: L, y: 2.12, w: 4.75, h: 3.75, barDir: "bar",
    chartColors: [NAVY, NAVY, NAVY, NAVY, "7F7F7F", RED],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0#", dataLabelFontSize: 10, dataLabelFontBold: true, dataLabelColor: BLACK,
    dataLabelFontFace: "+mn-lt",
    catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 10.5, catAxisLabelColor: BLACK, catAxisLabelFontBold: true,
    catAxisOrientation: "maxMin",
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 8,
    valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: false, barGapWidthPct: 45,
  });
  const x2 = L + 4.95, w2 = CW - 4.95;
  subhead(s, "2025년 가맹점 실적", x2, 1.78, w2);
  table(s, [
    ["브랜드", "가맹점 수", "폐점률", "순증가율"],
    ["담솥", "44", "13.5%", "+18.9%"],
    ["동양솥밥", "13", "10%", "+30%"],
    ["본우리반상", "26", "6.3%", { t: "+62.5%", c: RED }],
    ["솥밥예찬", "10곳 미만", { t: "25%", c: RED }, { t: "0%", c: RED }],
    [{ t: "한식 중위값", fill: GRAY }, "-", "18.2%", "-"],
  ], x2, 2.12, w2, [1.38, 1.12, 1.1, 1.18], { fontSize: 10.5, headSize: 10.5, center: true, rowH: [0.34, 0.4, 0.4, 0.4, 0.4, 0.4] });
  textBox(s, x2, 4.66, w2, 1.2, [
    { t: "상위 브랜드는 한식 중위값보다 폐점률이 낮고 순증 유지", b: true, s: 10, after: 4 },
    { t: "하위 브랜드는 순증 0%, 폐점률 25%로 이탈 시작", b: true, s: 10, after: 4 },
    { t: "솔솥 매장수는 기준이 서로 달라 추이 판단 보류", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  note(s, "* 솔솥은 공식 사이트 게시값, 나머지는 정보공개서 재게시 [원문 2차]. 2026 정보공개서 = 2025년 실적", 5.95);
  banner(s, "상위 브랜드 평균매출 5.5억~6.7억이 후발 브랜드의 비교 기준");
}

// ---------- 1. 국내 현황: 대기업 진입 ----------
{
  const s = newSlide("1. 국내 솥밥 사업 전개 현황", "출처: 누룩 CJ뉴스룸 2025-04-18, 손수헌 식품음료신문 2025-06-18, 찬장과 가매일식과 CJ프레시웨이 세계일보 2026-10-25, 열두달화덕 포인트데일리 2026-11-06, 본우리반상 아이뉴스24 2026-08-28, 아시아투데이 2026-10-26, 더퍼블릭 2026-11-20, 휴게소 정책브리핑 2026-10-30 [모두 원문]. <조사 범위에서>는 이번 조사에서 확인한 브랜드 기준이라는 뜻. 찬장의 1인 반상 여부와 메뉴는 확인 필요. 가매일식(현대그린푸드)은 메뉴 약 40종 중 볼락구이솥밥 1종인 일식 브랜드라 솥밥 브랜드로 세지 않음. 휴게소 직계약으로 가맹 브랜드가 직접 들어올 수 있다는 것은 [추론].");
  headline(s, "2025년 이후 새 솥밥 브랜드 3개가 모두 대기업 직영이고 본아이에프도 병원, 터미널로 확장 중이므로, 컨세션 입찰에서 솥밥 브랜드 간 경쟁을 전제로 제안 전략을 수립해야 함");
  subhead(s, "솥밥 중심 브랜드를 운영하는 기업 (대기업 4곳과 본아이에프)", L, 1.78);
  const n = 5, gap = 0.12, cw = (CW - gap * (n - 1)) / n;
  const cards = [
    ["누룩\nCJ푸드빌", ["2025-04 을지로", "낮 솥밥 반상, 밤 안주와 전통주", "37석, 사내 공모 파일럿"], NAVY],
    ["손수헌\n아워홈", ["병원, 실버타운 운영 기존 브랜드", "2025-06 인천공항 T1 입점", "156석"], NAVY],
    ["찬장\n풀무원푸드앤컬처", ["2026-10 스타필드 운정", "프리미엄 솥밥 전문점", "메뉴, 1인 반상 여부 확인 필요"], NAVY],
    ["열두달화덕\n롯데GRS", ["2026-11 롯데백화점 강남", "화덕 생선구이와 솥밥", "25평 42석"], NAVY],
    ["본우리반상\n본아이에프", ["31개점(특수상권 25, 2026-08)", "병원, 터미널 복수 브랜드 컨세션", "2026년 말 50호점 목표"], RED],
  ];
  cards.forEach((c, i) => {
    card(s, L + i * (cw + gap), 2.12, cw, 2.0, c[0], c[1], c[2], { hh: 0.6, hs: 11, size: 10, after: 5, valign: "top" });
  });
  subhead(s, "컨세션과 입찰 환경", L, 4.35);
  const hw = (CW - 0.3) / 2;
  card(s, L, 4.69, hw, 1.2, "공항 컨세션", [
    "CJ프레시웨이 인천공항 4개 점포 약 1,500석",
    "2026년 상반기 컨세션 매출 전년 동기 대비 57% 증가",
  ], NAVY, { size: 10, hh: 0.32, hs: 10.5 });
  card(s, L + hw + 0.3, 4.69, hw, 1.2, "휴게소 직계약 시범사업 (8개소)", [
    "수수료 33% 수준 → 8~9%(관리비 별도)",
    "가맹 브랜드가 운영사 없이 직접 들어올 경로 [추론]",
  ], NAVY, { size: 10, hh: 0.32, hs: 10.5 });
  note(s, "참고: 가매일식(현대그린푸드)은 일식 메뉴 약 40종 중 솥밥 1종이라 솥밥 브랜드로 세지 않음", 6.0);
  banner(s, "대기업 4곳과 본아이에프가 솥밥 중심 브랜드 운영 중");
}

// ---------- 2. 일본 현황 ----------
{
  const s = newSlide("2. 일본 솥밥 사업 전개 현황", "출처: 四六時中(시로쿠지추) 이온이하트 보도자료 2025-10-06, 2024-11 테이블 레스토랑 93은 [검색요약], 94는 2026-11 공식 검색. さち福や(사치후쿠야) 후지오푸드그룹 본사 FY2025 유가증권보고서. 象印食堂(조지루시 식당) BCN 2025-11-05, 누계 67만 명은 [검색요약]. いくしか(이쿠시카), KOTORABIYORI PR TIMES 2026-10-16, 紬(츠무기) 유통뉴스 2026-05-12. 쌀값은 농림수산성 상대거래가격 자료 [검색요약]: 2024-09 2만 2,700엔/현미 60kg, 전년 같은 달 대비 +48%. 오히쓰 = 나무 밥통, 다시차즈케 = 밥에 육수를 부어 먹는 방식, 도나베 = 질냄비.");
  headline(s, "일본 솥밥은 체인 점포수 보합의 성숙 카테고리이나 신규 출점이 밥 자체를 내세운 도나베 업태와 공항 고단가 업태에서 나타나므로, 이 방식을 2기 검토 대상으로 두어야 함");
  subhead(s, "일본 솥밥 업태 세 갈래", L, 1.78);
  const cw = (CW - 0.3) / 3;
  card(s, L, 2.12, cw, 2.1, "정식 체인: 점포 보합", [
    "四六時中(시로쿠지추): 테이블 레스토랑 93(2024-11) → 94(2026-11)",
    "さち福や(사치후쿠야): 45점, 2025년 직영 매출 전년 대비 103.9%",
    "오히쓰(나무 밥통) 밥, 다시차즈케 마무리",
  ], NAVY, { size: 10, after: 5, valign: "top" });
  card(s, L + cw + 0.15, 2.12, cw, 2.1, "밥 자체를 내세운 신업태", [
    "象印食堂(밥솥 제조사): 쌀 3종 × 취반 3종, 소량 리필, 2026-02 3호점",
    "いくしか(이쿠시카): 도나베 밥 리필, 평일 1시간 대기",
    "KOTORABIYORI: 이달의 쌀 월 교체, 2026-10 개점",
  ], RED, { size: 10, after: 5, valign: "top" });
  card(s, L + 2 * (cw + 0.15), 2.12, cw, 2.1, "공항 고단가 단일 업태", [
    "紬(츠무기) 간사이공항 T1, 2026-06",
    "솥밥 정식 4,400~4,950엔",
    "18.48평 28석, 다시차즈케 마무리",
    "일반 정식 체인은 1,000엔대",
  ], NAVY, { size: 10, after: 5, valign: "top" });
  subhead(s, "한국 솥밥과 다른 점 [추론]", L, 4.45);
  table(s, [
    ["구분", "한국", "일본", "아모제가 참고할 점"],
    ["내세우는 것", "솥밥 위 토핑(스테이크, 가지, 전복)", "밥 자체(쌀 품종, 취반, 리필)", "토핑 경쟁과 다른 차별화 방향"],
    ["마무리", "숭늉, 누룽지는 매장마다 다름", "다시차즈케 마무리가 표준 공정", "마무리 방식을 차별 요소로 활용"],
  ], L, 4.78, CW, [1.4, 2.6, 2.6, 3.13], { fontSize: 10, headSize: 10.5, rowH: [0.3, 0.42, 0.42] });
  banner(s, "밥 자체를 내세운 포맷은 2기 검토 대상(C안)");
}

// ---------- 3. 수명주기 판단 ----------
{
  const s = newSlide("3. 국내 솥밥 수명주기 판단", "근거: 순증가율, 폐점률, 평균매출은 2026 정보공개서 재게시 [원문 2차]. 업종전환 11곳은 이넷뉴스 2026-07-16. 햇반 솥반 3,000만 개는 파이낸셜뉴스 2025-02-18. 죽이야기 메뉴 확장은 신아일보 2026-01-06. 포맷별 위치와 판단 기준은 작성자 판단 [추론]. 01 조사 원본의 <성숙기 중반>은 기준이 다른 솔솥 매장 수를 이어 붙였고 2025년 순증 지표를 빠뜨려 팩트체크 뒤 <성숙기 초입(추정)>으로 낮춤.");
  headline(s, "쇠퇴기 근거는 확인되지 않고 2025년에도 주요 브랜드가 순증했으므로, 현 단계를 성숙기 초입으로 추정하고 2022~2025년 정보공개서로 확정해야 함");
  subhead(s, "포맷별 위치", L, 1.78);
  const cw = (CW - 0.3) / 3;
  const pos = [
    ["1인 솥밥 전문점(솔솥, 담솥형)", "성숙기 초입(추정)", "업종전환 판촉, 해외 확장, 하위 브랜드 정체", RED],
    ["솥밥 반상(본우리반상형)", "성장기 후반(추정)", "본우리반상 2025년 +62.5%, 대기업 4곳 진입", NAVY],
    ["메뉴로서의 솥밥", "일상식으로 정착", "햇반 솥반 3,000만 개, 냉동 솥밥, 죽이야기 메뉴 확장", NAVY],
  ];
  pos.forEach((p, i) => {
    const x = L + i * (cw + 0.15);
    headerBox(s, x, 2.12, cw, 0.36, p[0], p[3], 11);
    textBox(s, x, 2.48, cw, 1.08, [
      { t: p[1], s: 15, c: p[3] === RED ? RED : NAVY, after: 4 },
      { t: p[2], s: 9.5 },
    ], { border: BLACK, valign: "middle", align: "center" });
  });
  subhead(s, "1인 솥밥 전문점의 판단 근거", L, 3.76);
  const hw = (CW - 0.3) / 2;
  card(s, L, 4.1, hw, 1.95, "성숙 신호", [
    "조사 범위의 새 솥밥 브랜드 3개 모두 대기업 직영",
    "담솥 가맹 47곳 중 11곳이 업종전환, 솥밥 머신 무상 판촉",
    "솔솥, 담솥, 동양솥밥 해외 확장",
    "하위 브랜드 솥밥예찬 순증 0%, 폐점률 25%",
  ], NAVY, { size: 10, after: 4 });
  card(s, L + hw + 0.3, 4.1, hw, 1.95, "반대 근거", [
    "2025년 순증 담솥 +18.9%, 동양솥밥 +30%",
    "담솥 폐점률 13.5% (한식 중위값 18.2%)",
    "상위 브랜드 평균매출 5.5억~6.7억 (한식 중위값 3.5억)",
    "브랜드 단위 대량 폐점 사례 확인 못함",
  ], RED, { size: 10, after: 4 });
  banner(s, "2026년 순증 0% 안팎이면 성숙기 확정, 순감 확대 시 쇠퇴기");
}

// ---------- 3. 지표별 근거 ----------
{
  const s = newSlide("3. 국내 솥밥 수명주기 판단", "<성숙기라면> 열의 기준은 작성자가 정한 판단 틀 [추론]. 사실 근거는 <지금 관찰된 것> 열에만 있음. 담솥 솥밥 16종은 공식 사이트 메인 메뉴 17종 중(2026-12-08 열람). 솔솥 망원점 폐점, 도꼭지 축소는 [검색요약]. 검색 관심도는 네이버 데이터랩 미조회.");
  headline(s, "9개 지표 중 6개는 성숙 신호, 1개는 쇠퇴 아님으로 나타났으나 매장수와 검색 관심도 2개는 판단 보류이므로, 정보공개서와 데이터랩으로 확정해야 함");
  subhead(s, "지표별 근거", L, 1.78);
  const M = { t: "성숙", c: NAVY }, H = { t: "보류", c: RED };
  table(s, [
    ["지표", "성숙기라면", "지금 관찰된 것", "판단"],
    ["선두 브랜드 매장수", "정체, 순증 둔화", "담솥 2025년 +18.9%. 솔솥은 같은 기준 연도별 수치 없음", H],
    ["평균매출, 폐점률", "상위 유지, 하위 이탈", "상위 5.5억~6.7억, 폐점률 6.3~13.5%. 솥밥예찬 폐점률 25%", M],
    ["신규 진입자 성격", "대기업, 인접 업종 진입", "새 솥밥 브랜드 3개 모두 대기업 직영, 죽이야기 메뉴 확장", M],
    ["가맹 모집 방식", "업종전환, 장비 지원 판촉", "담솥 업종전환 11곳, 솥밥 머신 무상(10호점 한정)", M],
    ["확장 무대", "해외, 특수상권", "솔솥 태국, 담솥 베트남, 미국, 태국, 동양솥밥 대만", M],
    ["상품 경쟁", "메뉴 가짓수 확대", "담솥 메인 17종 중 솥밥 16종, 동양솥밥 20종 이상", M],
    ["가정간편식 대체", "제조사가 매장 메뉴 상품화", "햇반 솥반 누적 1,000만 개(2023-01) → 3,000만 개(2025-02)", M],
    ["대량 폐점", "개별 폐점", "개별 매장 폐점만 확인, 브랜드 단위 축소 사례 없음", { t: "쇠퇴 아님", c: BLUE }],
    ["검색 관심도", "고원", "네이버 데이터랩 미조회", H],
  ], L, 2.12, CW, [1.85, 2.2, 4.68, 1.0], { fontSize: 10, headSize: 10.5, rowH: [0.3, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42] });
  banner(s, "판단 보류 2개 지표는 정보공개서와 데이터랩으로 확인");
}

// ---------- 4. 적합도 ----------
{
  const s = newSlide("4. 아모제 신규 브랜드 적합도", "평가 기준은 사용자 확인 사항. 적합도 등급(상, 중, 하)은 측정값이 없는 작성자 판단 [추론]. 입찰 차별화 근거 중 브랜드 운영 사실은 [원문], 같은 입찰에서 맞붙는다는 판단은 [추론]. 40~60대 수용도는 [추론]. 일본 쌀값은 [검색요약]. 2026-12-02 3C 분석에서 K1(솥밥 반상)을 보류로 둔 판단과 같은 결론. 공항 매장 개선은 퓨처랩 업무 범위가 아님 [사용자확인].");
  headline(s, "솥밥은 센트럴키친 없이 매장 조리 표준화가 쉬워 컨세션 운영에 맞으나, 방문 이유를 만들 신규성과 입찰 차별화가 약하므로 1기 단독 브랜드 후보에서 제외해야 함");
  const crit = [["회장", "줄 서는 맛집을 만들어\n자사 사업장에 입점"], ["상무", "직영으로 검증한 뒤\n다점포 확장"], ["컨세션", "입찰에서 내세울\n자체 브랜드"], ["실행 조건", "센트럴키친 없음,\n파일럿샵 1년 검증"]];
  subhead(s, "평가 기준 [사용자확인]", L, 1.78);
  const cw = (CW - 0.3) / 4;
  crit.forEach((c, i) => {
    const x = L + i * (cw + 0.1);
    headerBox(s, x, 2.12, cw, 0.3, c[0], NAVY, 10.5);
    textBox(s, x, 2.42, cw, 0.55, [{ t: c[1], s: 9.5 }], { border: BLACK, valign: "middle", align: "center" });
  });
  const lo = { t: "하", c: RED, align: "center" }, hi = { t: "상", c: BLUE, align: "center" }, mid = (t) => ({ t, align: "center" });
  table(s, [
    ["기준", "적합도", "근거"],
    ["방문 이유(신규성)", lo, "대기업 직영 중심의 신규 출시 단계로 솥밥만으로 오는 손님은 제한적. 시그니처 메뉴 1종으로 방문 이유 확보 필요"],
    ["입찰 차별화", lo, "대기업 4곳과 본아이에프가 솥밥 중심 브랜드 운영 중. 발주처가 보기에 기존 솥밥 브랜드 중 하나가 될 가능성"],
    ["다점포 확장성", mid("중하"), "상위 평균매출 5.5억~6.7억이 비교 기준. 후발 동양솥밥 +30% 순증으로 여지는 있으나 그 수치를 넘을 근거 필요"],
    ["컨세션 운영", hi, "솥밥 머신으로 조리 편차 최소화, 공항, 병원, 터미널 운영 사례 있음"],
    ["센트럴키친 없이 운영", hi, "매장 취반 기본으로 센트럴키친 의존도 낮음. 반찬 가짓수 증가 시 인력 부담"],
    ["내부 자산", mid("중"), "공항 매장에서 솥밥 운영 경험, 솥밥 품질 양호 [사용자확인]"],
    ["원가 리스크", mid("중"), "쌀이 원가 중심. 일본은 2024-09 쌀값 전년 대비 +48%. 국내 쌀값 추이 확인 필요"],
  ], L, 3.12, CW, [1.9, 0.85, 6.98], { fontSize: 10, headSize: 10.5, rowH: [0.28, 0.44, 0.44, 0.44, 0.36, 0.36, 0.36, 0.36] });
  banner(s, "운영은 쉽고 차별화는 어려워 1기 단독 브랜드로는 부적합");
}

// ---------- 4. 세 가지 안 ----------
{
  const s = newSlide("4. 아모제 신규 브랜드 적합도", "7.6%는 데일리한국 2024-04-11 [원문], 2024년 1월 대비 2월(전달 대비) 그릇 단가로 솥밥 반상 출시(2023-11) 효과만으로 보기 어려움. 솔솥 스테이크솥밥, 담솥 가지솥밥은 공식 사이트 [원문]. 四六時中, 象印食堂, KOTORABIYORI의 밥 중심 방식 [원문]. 조건 3은 퓨처랩 <파일럿샵 1년 검증 후 확장> 원칙과 순서가 반대라 경영진 판단 필요 [추론]. 쌀 원가 상한 [ ]%는 구매 담당 확인 후 채움.");
  headline(s, "A안(솥밥 단독 브랜드)은 입찰 차별화가 약하므로, 1기 K2에 솥밥 업그레이드 메뉴를 접목하는 B안을 채택하고 밥 자체를 내세운 C안은 2기 검토 대상으로 두어야 함");
  subhead(s, "세 가지 안 비교", L, 1.78);
  table(s, [
    ["구분", "A. 솥밥 단독 신규 브랜드", { t: "B. 1기 브랜드의 솥밥 메뉴", fill: RED }, "C. 밥 자체를 내세운 일본식 포맷"],
    ["내용", "1인 솥밥 또는 솥밥 반상 단독 브랜드로 파일럿샵 운영", "K2에 공깃밥을 솥밥으로 바꾸는 옵션, 또는 대표 메뉴 한 가지만 솥밥", "쌀 품종 선택, 소량 리필, 누룽지와 숭늉 마무리. 공항, 백화점용 고단가"],
    ["장점", "운영 매뉴얼화 용이, 고객 거부감 낮음", "별도 브랜드 개발 없이 객단가 상승. 본우리반상 그릇 단가 +7.6%(전달 대비)", "토핑 경쟁과 다른 차별화. 외국인 고객에게 한국 쌀 품종 설명"],
    ["약점", "대기업 4곳, 본아이에프와 입찰 차별화 약함", "브랜드 정체성이 솥밥이 되지는 않음", "쌀값 리스크, 국내 검증 사례 없음"],
    ["권고", { t: "권하지 않음" }, { t: "권함", c: RED }, { t: "보류, 2기 검토" }],
  ], L, 2.12, CW, [1.0, 2.91, 2.91, 2.91], { fontSize: 10, headSize: 10.5, rowH: [0.32, 0.55, 0.55, 0.42, 0.34] });
  subhead(s, "솥밥 단독 브랜드를 요구받을 때의 조건", L, 4.48);
  const conds = [
    ["조건 1", "한 단어로 말할 수 있는 솥밥\n(솔솥 스테이크, 담솥 가지)"],
    ["조건 2", "토핑 대신 쌀 품종, 산지,\n도정일, 리필로 차별화"],
    ["조건 3", "첫 검증은 공항, 백화점일 수 있음\n(경영진 판단 필요)"],
    ["조건 4", "쌀값 [ ]% 상승 시\n리필, 가격 정책 사전 결정"],
  ];
  const cw = (CW - 0.3) / 4;
  conds.forEach((c, i) => {
    const x = L + i * (cw + 0.1);
    headerBox(s, x, 4.82, cw, 0.32, c[0], NAVY, 10.5);
    textBox(s, x, 5.14, cw, 0.95, [{ t: c[1], s: 10 }], { border: BLACK, valign: "middle", align: "center" });
  });
  banner(s, "B안 권함, A안 권하지 않음, C안 2기 검토");
}

// ---------- 4. 결합형 검토 ----------
{
  const s = newSlide("4. 아모제 신규 브랜드 적합도", "출처: 사용자 제공 오픈업 화면 캡처(2026-12-03), 3C분석/참고자료/오픈업_매출추정_202610.md. 국내 카드 결제 기반 추정치이고 실제 매출이 아님 [사용자제공, 오픈업 추정]. 고대안암병원점 가맹점, 2025-07 월매출 2억원 돌파 '전체 브랜드 중 단일 가맹점 최초'는 본그룹 보도자료 2025-08-29 [원문]. 2025년 가맹점 평균매출 4억 8,500만원(월 약 4,040만원) [원문 2차]. 고대안암을 빼면 나머지 평균 월 약 3,500만원 수준 [추론]. 오피스 매장은 식권, 법인 후불 결제가 카드 추정에서 빠질 수 있어 실제 매출이 더 높을 수 있음 [추론]. 솥밥 옵션 추가 금액 [검색요약].");
  headline(s, "본우리반상 매장별 분포를 바탕으로 보면 결합형은 특수상권의 점심 수요를 흡수하는 포맷이므로, 방문 이유를 만들려면 결합 메뉴를 대표 메뉴로 세워야 함");
  const lw = 5.3;
  subhead(s, "본우리반상 매장별 추정 매출 (오픈업, 2026년 10월)", L, 1.78, lw);
  table(s, [
    ["매장", "상권", "월 추정 매출", "점심 비중"],
    [{ t: "고대안암병원점(가맹)", c: RED }, "병원", { t: "1.6억~1.9억원", c: RED }, "67%"],
    ["한림대성심병원점", "병원", "3,700만~4,000만원", "66%"],
    ["여의도오투타워점", "오피스", "2,700만~2,900만원", "100%"],
    ["매장명 미확인", "[ ]", "1,500만~2,100만원", "73%"],
    ["노량진점", "학원가, 주거", "1,400만~1,700만원", "68%"],
    ["국회의사당역점", "오피스", "700만~1,000만원", "94%"],
  ], L, 2.12, lw, [1.7, 1.0, 1.7, 0.9], { fontSize: 9.5, headSize: 10, center: true, rowH: [0.3, 0.38, 0.38, 0.38, 0.38, 0.38, 0.38] });
  note(s, "국내 카드 결제 기반 추정치, 실제 매출 아님 [사용자제공, 오픈업 추정]", 4.73);
  const x2 = L + lw + 0.25, w2 = CW - lw - 0.25;
  subhead(s, "분포에서 읽은 것", x2, 1.78, w2);
  card(s, x2, 2.12, w2, 0.88, "입지가 매출을 좌우", [
    "고대안암병원점은 가맹점. 직영 운영의 결과가 아님",
  ], NAVY, { size: 9.5, hh: 0.3, hs: 10.5 });
  card(s, x2, 3.08, w2, 0.88, "같은 병원 상권도 약 4배 차이", [
    "병원 규모, 매장 위치 등 개별 조건 확인 필요",
  ], NAVY, { size: 9.5, hh: 0.3, hs: 10.5 });
  card(s, x2, 4.04, w2, 0.88, "점심에 매출 집중 (66~100%)", [
    "저녁 매출을 만들 메뉴 구성이 없음",
  ], NAVY, { size: 9.5, hh: 0.3, hs: 10.5 });
  subhead(s, "B안 적용 시 주의할 점", L, 5.05);
  textBox(s, L, 5.38, CW, 0.95, [
    { t: "대표 메뉴는 찌개 한 가지로 두고, 메뉴판, 간판, 입찰 제안서에 <솥밥 반상>을 앞세우지 않음", b: true, s: 10.5, after: 4 },
    { t: "반찬 가짓수로 정갈함을 보여 주는 방향은 피함. 입지가 매출을 정하는 구조를 따라갈 가능성이 큼 [추론]", b: true, s: 10.5 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "B안은 대표 메뉴 중심, 반찬 가짓수 경쟁은 피함");
}

// ---------- 5. 결정 요청과 다음 행동 ----------
{
  const s = newSlide("5. 결정 요청과 다음 행동", "담당과 기한은 미정이라 [ ]. 판단 기준: 2026년 순증이 0% 안팎이면 성숙기 확정, 순감이 커지면 쇠퇴기 진입, 2025년 수준 순증이 이어지면 성장기 후반으로 올려 잡음 [추론]. 검토 질문은 사업부장 검토용.");
  headline(s, "B안 반영과 C안 2기 등재 2건을 결정하고, 수명주기 확정용 정보공개서 수치와 원가 판단용 국내 쌀값 추이는 담당과 기한을 정해 확보해야 함");
  subhead(s, "결정 요청과 다음 행동", L, 1.78);
  table(s, [
    ["항목", "담당", "기한", "내용"],
    [{ t: "B안 반영 여부 결정", c: RED }, "사업부장", "[ ]", "K2 파일럿샵 메뉴에 솥밥 업그레이드 옵션 포함 여부"],
    [{ t: "C안 2기 검토 목록 등재", c: RED }, "사업부장", "[ ]", "밥 자체를 내세운 포맷을 2기 컨세션 후보로 둘지 결정"],
    ["정보공개서 연도별 수치 확보", "퓨처랩 [ ]", "[ ]", "솔솥, 담솥, 본우리반상, 동양솥밥 2022~2025년 가맹점 수, 신규, 종료, 해지"],
    ["검색 관심도 확인", "퓨처랩 [ ]", "[ ]", "네이버 데이터랩 검색어 솥밥 등 2019~2026 추이"],
    ["국내 쌀값 추이 확인", "구매 담당", "[ ]", "2024~2026 쌀 매입 단가, 솥밥 원가 리스크 판단"],
  ], L, 2.12, CW, [2.4, 1.2, 0.8, 5.33], { fontSize: 10.5, headSize: 11, rowH: [0.32, 0.42, 0.42, 0.42, 0.42, 0.42] });
  subhead(s, "사업부장 검토 과제", L, 4.75);
  textBox(s, L, 5.08, CW, 1.25, [
    { t: "과제 1 : 대기업 4곳과 본아이에프가 이미 브랜드를 낸 카테고리임. 병원, 터미널 컨세션에서 줄 서는 맛집을 만들려면 솥밥 외 방문 이유를 먼저 정해야 함", b: true, s: 10.5, after: 5 },
    { t: "과제 2 : 국내 솥밥 브랜드 중 밥 자체를 내세운 곳은 거의 없음 [추론]. 이 공백이 실제 수요인지 검색 관심도와 컨세션 시범 판매로 확인 필요", b: true, s: 10.5 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "2건 결정 후 데이터 확인 3건의 담당과 기한 지정");
}

// ---------- 부록. 확인 필요 사항 ----------
{
  const s = newSlide("부록. 확인 필요 사항", "팩트체크(03_팩트체크.md, 판정 62건) 미대조 항목. 솔솥 공식 사이트는 2026-12-07 열람, 12-08 재대조 때 HTTP 503. 호호솥밥, 솥밥예찬 정보 사이트는 접속 거부(403). 공정위 가맹사업거래 사이트 접속 불가로 재게시 사이트로 대신함.");
  headline(s, "솔솥 공식 수치, 동양솥밥 여의도점, 담솥 태국 계약일 등 원문 미확인 항목은 판단 근거에서 비중을 낮췄으므로, 본사 문의와 정보공개서 원문으로 추가 확인해야 함");
  subhead(s, "원문 미확인 항목", L, 1.78);
  table(s, [
    ["항목", "상태", "확인 방법"],
    ["솔솥 국내 64, 해외 매장수, 연평균 매출 6억 6,876만원", "12-07 열람, 12-08 재대조 실패(사이트 503)", "공식 사이트 재열람, 정보공개서 원문"],
    ["동양솥밥 여의도점 국내 17호점(2026-01)", "원문에서 찾지 못함 [검색요약]", "본사 문의 또는 보도 원문"],
    ["담솥 태국 마스터 프랜차이즈 계약일", "계약 사실은 원문 보도, 날짜 없음", "본사 보도자료"],
    ["찬장 메뉴, 1인 반상 여부", "기사에 메뉴명 없음", "매장 방문 또는 공식 채널"],
    ["가매일식, 찬장, 열두달화덕, 손수헌 가격", "확인 못함", "매장 방문, 메뉴판"],
    ["호호솥밥, 솥밥예찬 운영사, 가맹점 수", "정보 사이트 접속 거부", "공정위 정보공개서"],
    ["본우리반상 2026년 말 매장수", "목표 50호점 달성 여부 미확인", "2027-01 보도 확인"],
    ["일본 쌀값, 리필 무료 종료, 象印食堂 방문객", "[검색요약]만 확인", "농림수산성, 보도 원문"],
  ], L, 2.12, CW, [3.9, 3.23, 2.6], { fontSize: 10, headSize: 10.5, rowH: [0.32, 0.5, 0.46, 0.46, 0.46, 0.46, 0.46, 0.46, 0.46] });
  banner(s, "확인 전 항목은 수치 근거로 쓰지 않음");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
