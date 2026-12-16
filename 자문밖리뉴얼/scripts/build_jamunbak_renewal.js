// 자문밖 리뉴얼 진행 방향 PPT 생성 스크립트. 양식 도우미는 솥밥브랜드조사/scripts/build_sotbap_deck.js와 같음.
// 실행: NODE_PATH=<pptxgenjs node_modules> node build_sotbap_deck.js <출력.pptx> [apply_theme.js 경로]
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "자문밖_리뉴얼_진행방향.pptx";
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
pres.title = "자문밖 리뉴얼 진행 방향";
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



// ================= 자문밖 리뉴얼 진행 방향 =================
// 근거: CLAUDE.md 확정 사실(자문밖), 사용자 발언(2026-12-03, 2026-12-15), 솥밥브랜드조사/20261207/04 보고서, benchmark/sub2_jamunbak.md(2026-11-24)

// ---------- 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("자문밖 리뉴얼 진행 방향", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("솥밥과 철판볶음 중심, 5가지 공용 프로틴 메뉴 재편", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("2026. 12  아모제 퓨처랩", { x: 1.0, y: 4.35, w: 9.05, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addNotes("근거 등급: [사용자확인] 사용자가 직접 확인한 사실, [원문] 페이지 직접 확인, [추론] 작성자 판단. 수치 목표는 두지 않고 리뉴얼 전 기록과 비교하는 기준으로 씀. 리뉴얼 메뉴 구성(솥밥, 철판볶음, 공용 프로틴 5종)은 2026-12-15 사용자 확인.");
}

// ---------- 1. 리뉴얼 방향 ----------
{
  const s = newSlide("1. 리뉴얼 방향", "현황은 사용자 확인 사항: 인천공항 T2 4층 안쪽, 40~50대 고객 꾸준한 유입, 메뉴는 탕, 한상, 비빔밥, 냉면, 저녁 안주, 게장. 솥밥 양호, 찌개와 볶음류 완성도 보완 필요. 구글 리뷰 수 적고 별점 낮음. 시그니처 메뉴와 외국인 유입 경로 부재, 공항 직원 재방문 흡수 약함(2026-12-03 사용자 진단). 손수헌은 아워홈 브랜드로 2025-06 인천공항 T1 4층 156석 입점, 수수솥밥 한상 [원문 식품음료신문 2025-06-18]. 매장 면적은 자료마다 달라(약 80평, 약 100평) 적지 않음.");
  headline(s, "자문밖은 솥밥 품질과 40~50대 고정 유입이 강점이나 메뉴가 넓고 찌개, 볶음 완성도와 리뷰 평점이 약하므로, 솥밥과 철판볶음 두 축으로 메뉴를 줄이고 시그니처 1개를 먼저 세워야 함");
  const lw = 5.3, rx = L + lw + 0.25, rw = CW - lw - 0.25;
  subhead(s, "현황 [사용자확인]", L, 1.78, lw);
  table(s, [
    ["구분", "내용"],
    [{ t: "강점", c: BLUE }, { lines: ["솥밥 품질 양호", "40~50대 고객 꾸준한 유입", "점심 식사, 저녁 안주를 함께 운영해 온 경험"] }],
    [{ t: "보완점", c: RED }, { lines: ["찌개, 볶음류 완성도", "메뉴 가짓수 대비 찾아올 이유가 되는 대표 메뉴 부재", "구글 리뷰 수 적고 평점 낮음", "외국인 유입 경로 부재"] }],
    ["경쟁", { lines: ["손수헌(아워홈) T1 4층 솥밥 한상 입점(2025-06) [원문]", "공항 직원 수요는 아모제 직원 급식과 겹침"] }],
  ], L, 2.12, lw, [1.0, 4.3], { fontSize: 10, headSize: 10.5, rowH: [0.3, 0.95, 1.25, 0.75] });
  subhead(s, "리뉴얼 원칙", rx, 1.78, rw);
  card(s, rx, 2.12, rw, 1.02, "① 상품 : 메뉴 재편", [
    "공용 프로틴 5종으로 메뉴 재편",
    "솥밥 + 철판볶음 시그니처 1개 확정",
  ], RED, { size: 10, hh: 0.32, hs: 11 });
  card(s, rx, 3.24, rw, 1.02, "② 매장 : 운영 설계", [
    "솥밥 취반, 철판 조리를 피크 시간 안에",
    "양념 베이스 계량 기준 고정",
  ], NAVY, { size: 10, hh: 0.32, hs: 11 });
  card(s, rx, 4.36, rw, 1.02, "③ 알리기 : 평점 회복 후", [
    "시그니처 1개 중심 노출",
    "외국인 대상 지도, 다국어 메뉴",
  ], NAVY, { size: 10, hh: 0.32, hs: 11 });
  note(s, "상품이 정비되기 전, 평점이 낮은 상태에서는 유입 확대를 권하지 않음", 5.62);
  banner(s, "순서는 메뉴, 운영, 알리기이고 평점 회복 전 유입 확대는 보류");
}

// ---------- 2. 메뉴 구성 방향 ----------
{
  const s = newSlide("2. 메뉴 구성 방향", "공용 프로틴 5종(돼지고기, 소고기, 닭고기, 오징어, 새우)과 철판볶음, 솥밥 중심 재편은 2026-12-15 사용자 확인. 돼지고기 철판볶음은 제육볶음. 솥밥 품질 양호, 찌개와 볶음류 보완 필요는 [사용자확인]. 공용 구조로 발주, 손질 품목이 줄어든다는 판단, 시그니처 1개를 구분해 보여야 한다는 판단은 [추론]. 솥밥에 넣을 프로틴과 시그니처 프로틴은 시식, 테스트 판매 결과로 정함. 주문 후 취반 약 20분은 일본 元祖 釜めし春 사례 [원문 닛쇼쿠 2010], 도나베 시차 취반은 おちゃわん 사례 [원문 PR TIMES]. 공항 화기, 배기 기준은 인천공항공사 확인 필요.");
  headline(s, "돼지고기, 소고기, 닭고기, 오징어, 새우 5가지 프로틴을 철판볶음, 솥밥, 안주에 공용으로 쓰면 발주, 손질 품목이 줄어들므로, 이 중 시그니처 1개를 정하고 메뉴를 재편해야 함");
  subhead(s, "공용 프로틴 메뉴 구조", L, 1.78);
  const O = { t: "O", align: "center" };
  table(s, [
    ["판매 형태", "돼지고기", "소고기", "닭고기", "오징어", "새우"],
    ["철판볶음 1인 한상(점심)", O, O, O, O, O],
    ["철판볶음 2인 안주(저녁)", O, O, O, O, O],
    ["솥밥", { t: "기존 솥밥 유지. 5종 중 솥밥과 맞는 프로틴만 골라 종류를 최소화(시식으로 선택)", colspan: 5 }],
    [{ t: "시그니처", c: RED }, { t: "테스트 판매에서 가장 많이 팔린 프로틴 1개. 철판볶음 + 솥밥 한 상, 누룽지, 숭늉 마무리 순서를 메뉴로 고정 [추론]", colspan: 5, c: RED }],
    ["기존 메뉴", { t: "탕, 냉면, 비빔밥, 게장은 POS 판매 비중과 원가율로 유지, 축소 결정", colspan: 5 }],
  ], L, 2.12, CW, [2.33, 1.48, 1.48, 1.48, 1.48, 1.48], { fontSize: 10, headSize: 10.5, rowH: [0.3, 0.34, 0.34, 0.34, 0.42, 0.34] });
  note(s, "O : 공용 사용. 같은 손질 팩을 점심 한상과 저녁 안주에 함께 씀", 4.24);
  subhead(s, "운영 조건", L, 4.6);
  const cw = (CW - 0.45) / 4;
  card(s, L, 4.94, cw, 1.42, "공용 손질", [
    "5종을 1회분 팩으로 손질, 계량",
    "공용 소스 베이스, 계량표 고정",
  ], NAVY, { size: 9.5, hh: 0.32, hs: 11 });
  card(s, L + (cw + 0.15), 4.94, cw, 1.42, "시그니처 구분", [
    "5종이 같은 무게로 보이면 찾아올 이유가 흐려짐",
    "메뉴판 첫 칸, 사진 중심 배치",
  ], RED, { size: 9.5, hh: 0.32, hs: 11 });
  card(s, L + 2 * (cw + 0.15), 4.94, cw, 1.42, "솥밥 취반", [
    "주문 후 취반은 공항 대기 시간과 충돌",
    "시차 선취반, 1인 솥 회전 설계",
  ], NAVY, { size: 9.5, hh: 0.32, hs: 11 });
  card(s, L + 3 * (cw + 0.15), 4.94, cw, 1.42, "철판 방식", [
    "매장 시연형 : 화력, 배기, 화기 기준 확인",
    "주방 조리 후 철판 제공형",
  ], NAVY, { size: 9.5, hh: 0.32, hs: 11 });
  banner(s, "시그니처 프로틴과 철판 방식을 먼저 정해야 주방 설계 가능");
}

// ---------- 3. 실행 순서와 판단 지표 ----------
{
  const s = newSlide("3. 실행 순서와 판단 지표", "판단 지표는 수치 목표 대신 리뉴얼 전 POS, 구글 리뷰 기록과 비교함. 평점이 낮은 상태에서 유입을 늘리면 낮은 평점이 먼저 노출된다는 판단은 [추론]. 리뉴얼 뒤 솥밥 선택률, 피크 제공 시간 실측값은 신규 브랜드 K2의 솥밥 옵션(04 보고서 B안) 판단 자료로 쓸 수 있음.");
  headline(s, "리뷰 평점이 낮은 상태에서 유입을 늘리면 낮은 평점이 먼저 노출되므로, 시그니처 확정, 운영 안정, 평점 회복을 차례로 확인한 뒤 외국인 대상 알리기를 집행해야 함");
  const cw = (CW - 0.3) / 3;
  const steps = [
    ["1단계 메뉴 확정", ["시그니처 후보 2~3개 내부 시식", "공항 직원 대상 테스트 판매", "프로틴 손질 규격, 가격, 계량표 확정"]],
    ["2단계 운영 안정", ["피크 제공 시간, 솥밥 대기 측정", "품질 편차 점검, 직원 교육", "리뷰 응대 기준 마련"]],
    ["3단계 알리기", ["구글 지도 사진, 시그니처 정보 정비", "영문, 일문, 중문 메뉴", "시그니처 1개 중심 노출"]],
  ];
  steps.forEach((st, i) => {
    const x = L + i * (cw + 0.15);
    chevron(s, x, 1.82, cw + 0.1, 0.42, st[0], 12, i === 0 ? RED : NAVY);
    textBox(s, x, 2.3, cw, 1.05, st[1].map(t => ({ t, b: true, s: 10, after: 3 })), { border: BLACK, valign: "middle" });
  });
  subhead(s, "판단 지표", L, 3.55);
  table(s, [
    ["지표", "기록 방법", "판단 기준(리뉴얼 전과 비교)"],
    ["시그니처 주문 비중", "POS 메뉴별 판매", "테스트 판매 1위 메뉴를 시그니처로 확정 후 2단계"],
    ["피크 제공 시간, 솥밥 대기", "점심 피크 주문부터 제공까지 기록", "리뉴얼 전보다 늘지 않으면 3단계"],
    ["구글 평점, 리뷰 수", "구글 지도 월별 기록", "신규 리뷰 평균이 기존 평점을 넘으면 알리기 확대"],
    ["객단가", "POS 영수증 평균", "리뉴얼 전 대비 변화로 효과 판단"],
    ["저녁 매출 비중", "POS 시간대별 매출", "철판볶음 안주 효과 판단"],
    ["프로틴 5종 폐기율", "구매, 재고 기록", "공용 구조 효과 판단"],
  ], L, 3.89, CW, [2.6, 3.0, 4.13], { fontSize: 10, headSize: 10.5, center: true, rowH: [0.3, 0.33, 0.33, 0.33, 0.33, 0.33, 0.33] });
  note(s, "리뉴얼 실측값(솥밥 선택률, 피크 제공 시간)은 신규 브랜드 K2 솥밥 옵션 판단 자료로 공유", 6.2);
  banner(s, "결정 3건 : 시그니처 프로틴, 철판 방식, 정리할 메뉴 범위");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
