// 퓨처랩 사업전략 2차 보고 (2026-12-29 회장 2차 회의) 생성 스크립트
// 과제: ① 한식 후보군 비교(장안옥은 후보 중 하나) ② 양식 콘셉트 구체화. 근거는 CLAUDE.md '회장 미팅 결과와 2차 회의 과제(2026-12-24)'
// 내용은 meeting2_data.json(한식 후보, 양식, 논의사항). 문구를 고칠 때는 JSON만 고치고 다시 빌드
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_meeting2_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "50_퓨처랩_사업전략_2차보고.pptx";
const THEME_JS = process.argv[3];
const D = require("./meeting2_data.json");

const F = "맑은 고딕";
const NAVY = "1F3864", BANNER = "002060", BLUE = "0B5CAB", RED = "C00000";
const GRAY = "F2F2F2", MID = "595959", BLACK = "000000", WHITE = "FFFFFF", PALE = "D9E2F3", GOLD = "FFC000";

const THEME = {
  name: "Amoje Strategy", headFontFace: F, bodyFontFace: F,
  colors: { dk1: BLACK, lt1: WHITE, dk2: NAVY, lt2: GRAY, accent1: NAVY, accent2: BLUE, accent3: RED, accent4: BANNER, accent5: MID, accent6: "A6A6A6", hlink: BLUE, folHlink: "7030A0" },
};

const pres = new pptxgen();
pres.defineLayout({ name: "AMOJE", width: 10.83, height: 7.5 });
pres.layout = "AMOJE";
pres.theme = { headFontFace: F, bodyFontFace: F };
pres.title = "퓨처랩 사업전략 2차보고";
pres.author = "아모제 퓨처랩";

const SN = { x: 5.12, y: 7.12, w: 0.6, h: 0.25, fontFace: F, fontSize: 9, bold: true, color: BLACK, align: "center" };
pres.defineSlideMaster({ title: "COVER", background: { color: WHITE }, objects: [] });
pres.defineSlideMaster({
  title: "CONTENT", background: { color: WHITE }, margin: [0.3, 0.3, 0.5, 0.3],
  objects: [
    { line: { x: 0.3, y: 0.8, w: 10.23, h: 0, line: { color: BLACK, width: 1.5 } } },
    { placeholder: { options: { name: "title", type: "title", x: 0.4, y: 0.2, w: 10.0, h: 0.55, fontFace: F, fontSize: 24, bold: true, color: BLACK, align: "left", valign: "middle", margin: 0 }, text: "" } },
  ],
  slideNumber: SN,
});

// ---------- 공통 도우미 ----------
const L = 0.55, CW = 9.73;
const RECT = pres.shapes.RECTANGLE;

function newSlide(title, notes) {
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText(title, { placeholder: "title" });
  if (notes) s.addNotes(notes);
  return s;
}
function headline(s, text) {
  if (text.length > 104) console.warn("헤드라인 김", text.length, text.slice(0, 20));
  s.addText(text, { x: 0.4, y: 0.81, w: 10.03, h: 0.8, fontFace: F, fontSize: 14, bold: true, color: BLACK, align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "headline" });
}
function subhead(s, text, x = L, y = 1.7, w = CW) {
  s.addText(text, { x, y, w, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: BLACK, align: "center", underline: { style: "sng" }, margin: 0, isTextBox: true });
}
function banner(s, text) {
  if (text.length > 46) console.warn("배너 김", text.length, text.slice(0, 20));
  s.addShape(RECT, { x: L, y: 6.5, w: CW, h: 0.5, fill: { color: BANNER }, line: { color: BANNER }, objectName: "banner" });
  s.addText(text, { x: L + 0.15, y: 6.5, w: CW - 0.3, h: 0.5, fontFace: F, fontSize: 14, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true });
}
function box(s, x, y, w, h, fill = WHITE, line = BLACK, lw = 0.75) {
  s.addShape(RECT, { x, y, w, h, fill: { color: fill }, line: { color: line, width: lw } });
}
function txt(s, x, y, w, h, text, size = 10, color = BLACK, align = "center", valign = "middle") {
  s.addText(text, { x, y, w, h, fontFace: F, fontSize: size, bold: true, color, align, valign, margin: 0, isTextBox: true });
}
// 여러 줄: 줄마다 { t, c, s } 또는 문자열
function lines(s, x, y, w, h, arr, size = 10, opt = {}) {
  const r = arr.map((a, i) => {
    const o = typeof a === "string" ? { t: a } : a;
    return { text: o.t, options: { fontFace: F, bold: true, fontSize: o.s || size, color: o.c || opt.color || BLACK, breakLine: i < arr.length - 1, paraSpaceAfter: opt.after ?? 2 } };
  });
  s.addText(r, { x, y, w, h, fontFace: F, align: opt.align || "center", valign: opt.valign || "middle", margin: opt.margin ?? [2, 4, 2, 4], isTextBox: true });
}
function headerBox(s, x, y, w, h, text, color = NAVY, size = 11.5) {
  s.addShape(RECT, { x, y, w, h, fill: { color }, line: { color } });
  txt(s, x, y, w, h, text, size, WHITE);
}
// 번호 목록(1. 2. 3.)
const num = (arr) => (arr.length > 1 ? arr.map((t, i) => (i + 1) + ". " + t) : arr);
function card(s, x, y, w, h, head, arr, opt = {}) {
  const hh = opt.hh || 0.34;
  headerBox(s, x, y, w, hh, head, opt.color || NAVY, opt.hs || 11);
  box(s, x, y + hh, w, h - hh, WHITE, opt.color || NAVY, 1);
  lines(s, x + 0.05, y + hh, w - 0.1, h - hh, opt.plain ? arr : num(arr), opt.size || 10, { after: opt.after ?? 3 });
}
function table(s, rows, x, y, w, colW, opt = {}) {
  const fs = opt.fontSize || 10;
  const body = rows.map((r, ri) => r.map((cell, ci) => {
    const c = typeof cell === "string" ? { t: cell } : cell;
    const isHead = ri === 0, isFirst = ci === 0;
    return {
      text: c.t, options: {
        fontFace: F, bold: true, fontSize: isHead ? (opt.headSize || fs + 0.5) : (c.s || fs),
        color: isHead ? WHITE : (c.c || BLACK), fill: { color: isHead ? NAVY : (c.fill || (isFirst ? GRAY : WHITE)) },
        align: c.align || "center", valign: "middle", border: { type: "solid", pt: 0.75, color: BLACK }, margin: opt.margin || [2, 4, 2, 4],
        colspan: c.colspan,
      },
    };
  }));
  s.addTable(body, { x, y, w, colW, rowH: opt.rowH, autoPage: false });
}
function note(s, text, y = 6.27, size = 7.5) { txt(s, L, y, CW, 0.2, text, size, MID); }
const colorOf = (k) => ({ red: RED, blue: BLUE, navy: NAVY, mid: MID }[k] || BLACK);

// 세로 3단 검토 카드: 머리(이름), 한 줄 판단, 태그 행, 아래 상자
function reviewCol(s, x, w, c, idx) {
  s.addShape(RECT, { x, y: 1.7, w, h: 0.56, fill: { color: NAVY }, line: { color: NAVY } });
  s.addText([{ text: c.no + " ", options: { color: GOLD } }, { text: c.name, options: { color: WHITE } }],
    { x: x + 0.05, y: 1.7, w: w - 0.1, h: 0.56, fontFace: F, fontSize: 11.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
  box(s, x, 2.3, w, 0.46, GRAY, "D9D9D9");
  txt(s, x + 0.05, 2.3, w - 0.1, 0.46, c.verdict, 10.5, RED);
  const ry = 2.82, rh = 0.66, tagW = 0.78;
  box(s, x, ry, w, rh * c.rows.length + 0.08, WHITE, NAVY, 1);
  c.rows.forEach((r, k) => {
    const y = ry + 0.06 + k * rh;
    box(s, x + 0.07, y + 0.03, tagW, rh - 0.1, PALE, PALE);
    txt(s, x + 0.07, y + 0.03, tagW, rh - 0.1, r[0], 9, NAVY);
    txt(s, x + tagW + 0.1, y + 0.03, w - tagW - 0.14, 0.3, r[1], 9.3, BLACK);
    txt(s, x + tagW + 0.1, y + 0.31, w - tagW - 0.14, 0.3, r[2], 8.6, MID);
  });
  const by = ry + rh * c.rows.length + 0.16, bh = 6.2 - by;
  const half = (bh - 0.06) / 2;
  [["강점", c.strength, BLUE], ["과제", c.task, RED]].forEach((b, k) => {
    const y = by + k * (half + 0.06);
    box(s, x, y, 0.55, half, b[2], b[2]);
    txt(s, x, y, 0.55, half, b[0], 10, WHITE);
    box(s, x + 0.55, y, w - 0.55, half, WHITE, b[2], 1);
    lines(s, x + 0.6, y, w - 0.65, half, b[1], 9, { after: 1 });
  });
}

// ---------- 1. 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addShape(RECT, { x: 0, y: 2.55, w: 10.83, h: 0.06, fill: { color: NAVY }, line: { color: NAVY } });
  txt(s, 0.8, 2.75, 9.23, 0.9, D.cover.title, 34);
  txt(s, 0.8, 3.65, 9.23, 0.45, D.cover.sub, 15, MID);
  s.addShape(RECT, { x: 0, y: 4.2, w: 10.83, h: 0.06, fill: { color: NAVY }, line: { color: NAVY } });
  txt(s, 0.8, 4.5, 9.23, 0.4, D.cover.date, 14);
}

// ---------- 2. 1차 보고 결과와 2차 안건 ----------
{
  const P = D.agenda;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const w = 4.3, gap = 1.13, x2 = L + w + gap;
  subhead(s, P.left.head, L, 1.72, w);
  subhead(s, P.right.head, x2, 1.72, w);
  P.left.items.forEach((it, i) => {
    const y = 2.14 + i * 0.98;
    box(s, L, y, w, 0.86, it.dim ? GRAY : WHITE, it.dim ? "BFBFBF" : NAVY, 1);
    box(s, L, y, 1.25, 0.86, it.dim ? "A6A6A6" : NAVY, it.dim ? "A6A6A6" : NAVY);
    txt(s, L, y, 1.25, 0.86, it.tag, 10.5, WHITE);
    lines(s, L + 1.3, y, w - 1.35, 0.86, [{ t: it.a, s: 11, c: it.dim ? MID : BLACK }, { t: it.b, s: 9.5, c: it.dim ? MID : RED }]);
  });
  s.addShape(pres.shapes.RIGHT_ARROW, { x: L + w + 0.2, y: 3.4, w: gap - 0.4, h: 0.7, fill: { color: RED }, line: { color: RED } });
  P.right.items.forEach((it, i) => {
    const y = 2.14 + i * 1.96, h = 1.84;
    headerBox(s, x2, y, w, 0.4, it.head, RED, 12);
    box(s, x2, y + 0.4, w, h - 0.4, WHITE, RED, 1);
    lines(s, x2 + 0.08, y + 0.4, w - 0.16, h - 0.4, num(it.lines), 10.5, { after: 4 });
  });
  banner(s, P.banner);
}

// ---------- 3. 한식 후보군 개요 ----------
{
  const P = D.hansikOverview;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  subhead(s, P.sub1);
  const gap = 0.12, w = (CW - gap * 2) / 3, h = 1.48;
  D.candidates.forEach((c, i) => {
    const x = L + (i % 3) * (w + gap), y = 2.08 + Math.floor(i / 3) * (h + 0.1);
    s.addShape(RECT, { x, y, w, h: 0.36, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([{ text: c.no + " ", options: { color: GOLD } }, { text: c.name, options: { color: WHITE } }],
      { x, y, w, h: 0.36, fontFace: F, fontSize: 11.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
    box(s, x, y + 0.36, w, h - 0.36, WHITE, NAVY, 1);
    lines(s, x + 0.06, y + 0.38, w - 0.12, h - 0.4, [
      { t: c.concept, s: 10.5, c: RED },
      { t: "참고 : " + c.ref, s: 9.3 },
      { t: c.menu, s: 9.3, c: MID },
    ], 10, { after: 4 });
  });
  const cy = 5.3;
  subhead(s, P.sub2, L, cy - 0.02);
  const cw = (CW - 0.08 * 4) / 5;
  P.criteria.forEach((k, i) => {
    const x = L + i * (cw + 0.08);
    headerBox(s, x, cy + 0.34, cw, 0.3, k[0], BLUE, 10.5);
    box(s, x, cy + 0.64, cw, 0.44, WHITE, BLUE, 1);
    txt(s, x + 0.04, cy + 0.64, cw - 0.08, 0.44, k[1], 8.8);
  });
  banner(s, P.banner);
}

// ---------- 4, 5. 후보별 검토 ----------
D.hansikReview.forEach((P) => {
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const gap = 0.12, w = (CW - gap * 2) / 3;
  P.ids.forEach((id, i) => reviewCol(s, L + i * (w + gap), w, D.candidates[id], i));
  note(s, P.note, 6.26);
  banner(s, P.banner);
});

// ---------- 6. 비교와 우선순위 ----------
{
  const P = D.hansikCompare;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  subhead(s, P.sub);
  const SYM = { 3: "●", 2: "◐", 1: "○" };
  const head = ["후보"].concat(P.cols, ["종합"]);
  const rows = [head].concat(P.rows.map((r) => {
    const hi = r.rank === 1;
    const fill = hi ? "FFF2CC" : undefined;
    return [{ t: r.name, fill: hi ? "FFE699" : GRAY, s: 10 }]
      .concat(r.cells.map((c) => ({ t: SYM[c[0]] + " " + c[1], fill, s: 8.8, c: c[0] === 1 ? RED : BLACK })))
      .concat([{ t: r.total, fill, s: 10, c: hi ? RED : BLACK }]);
  }));
  table(s, rows, L, 2.08, CW, [1.55, 1.2, 1.2, 1.2, 1.2, 1.2, 1.2, 0.98], { rowH: 0.56, headSize: 10 });
  note(s, P.legend, 6.06, 8.5);
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 7. 권고 ----------
{
  const P = D.hansikReco;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const w1 = 3.5, w2 = 2.95, w3 = 3.04, g = 0.12;
  subhead(s, P.reco.head, L, 1.7, w1);
  box(s, L, 2.08, w1, 0.7, "FFF2CC", RED, 1.5);
  lines(s, L, 2.08, w1, 0.7, [{ t: P.reco.pick, s: 14, c: RED }, { t: P.reco.pickSub, s: 9.5 }]);
  P.reco.reasons.forEach((r, i) => {
    const y = 2.88 + i * 0.8;
    box(s, L, y, 0.42, 0.72, NAVY, NAVY);
    txt(s, L, y, 0.42, 0.72, String(i + 1), 14, WHITE);
    box(s, L + 0.42, y, w1 - 0.42, 0.72, WHITE, NAVY, 1);
    lines(s, L + 0.47, y, w1 - 0.52, 0.72, [{ t: r[0], s: 10.2 }, { t: r[1], s: 8.8, c: MID }]);
  });
  const x2 = L + w1 + g;
  subhead(s, P.absorb.head, x2, 1.7, w2);
  P.absorb.items.forEach((r, i) => {
    const y = 2.08 + i * 1.0;
    headerBox(s, x2, y, w2, 0.28, r[0], BLUE, 10);
    box(s, x2, y + 0.28, w2, 0.64, WHITE, BLUE, 1);
    lines(s, x2 + 0.04, y + 0.28, w2 - 0.08, 0.64, [{ t: r[1], s: 9.8 }, { t: r[2], s: 8.6, c: MID }]);
  });
  const x3 = x2 + w2 + g;
  subhead(s, P.options.head, x3, 1.7, w3);
  P.options.items.forEach((r, i) => {
    const y = 2.08 + i * 1.34, h = 1.24;
    headerBox(s, x3, y, w3, 0.3, r.head, i === 0 ? RED : NAVY, 10.5);
    box(s, x3, y + 0.3, w3, h - 0.3, WHITE, i === 0 ? RED : NAVY, 1);
    lines(s, x3 + 0.05, y + 0.3, w3 - 0.1, h - 0.3, r.lines, 9.3, { after: 2 });
  });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 8. 양식 콘셉트 ----------
{
  const P = D.yangsikConcept;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const gap = 0.12, w = (CW - gap * 2) / 3;
  P.define.forEach((c, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, 1.7, w, 0.32, c.head, NAVY, 11);
    box(s, x, 2.02, w, 0.92, WHITE, NAVY, 1);
    lines(s, x + 0.05, 2.02, w - 0.1, 0.92, [{ t: c.a, s: 11.5, c: RED }, { t: c.b, s: 9.3 }, { t: c.c, s: 9.3, c: MID }], 10, { after: 3 });
  });
  subhead(s, P.sub, L, 3.06);
  table(s, P.table, L, 3.42, CW, [1.35, 2.6, 2.6, 3.18], { rowH: 0.44, fontSize: 9.3, headSize: 10.5 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 9. 양식 메뉴와 가격 ----------
{
  const P = D.yangsikMenu;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  subhead(s, P.sub);
  const gap = 0.3, w = (CW - gap * 2) / 3;
  P.steps.forEach((c, i) => {
    const x = L + i * (w + gap), top = 2.5 - i * 0.2, h = 4.45 - top;
    headerBox(s, x, top, w, 0.4, c.head, c.main ? RED : NAVY, 12);
    box(s, x, top + 0.4, w, h - 0.4, c.main ? "FFF2CC" : WHITE, c.main ? RED : NAVY, 1.25);
    lines(s, x + 0.06, top + 0.4, w - 0.12, h - 0.4, [{ t: c.price, s: 13, c: RED }].concat(c.menus.map((t) => ({ t, s: 10 }))).concat([{ t: c.role, s: 9, c: MID }]), 10, { after: 4 });
    if (i < 2) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + w + 0.04, y: 3.3, w: gap - 0.08, h: 0.36, fill: { color: MID }, line: { color: MID } });
  });
  const y2 = 4.6, hw = (CW - 0.12) / 2;
  card(s, L, y2, hw, 1.6, P.table1.head, P.table1.lines, { color: BLUE, size: 9.8 });
  card(s, L + hw + 0.12, y2, hw, 1.6, P.table2.head, P.table2.lines, { color: NAVY, size: 9.8 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 10. 양식 공간과 상권 ----------
{
  const P = D.yangsikSpace;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const hw = (CW - 0.14) / 2, x2 = L + hw + 0.14;
  subhead(s, P.space.head, L, 1.7, hw);
  P.space.items.forEach((r, i) => {
    const y = 2.08 + i * 0.6;
    box(s, L, y, 1.3, 0.52, PALE, PALE);
    txt(s, L, y, 1.3, 0.52, r[0], 9.8, NAVY);
    box(s, L + 1.3, y, hw - 1.3, 0.52, WHITE, NAVY, 1);
    lines(s, L + 1.34, y, hw - 1.38, 0.52, [{ t: r[1], s: 9.8 }, { t: r[2], s: 8.5, c: MID }], 10, { after: 0 });
  });
  subhead(s, P.area.head, x2, 1.7, hw);
  const big = (CW - 0.14) / 2;
  P.area.kpis.forEach((k, i) => {
    const kw = (hw - 0.16) / 3, x = x2 + i * (kw + 0.08);
    box(s, x, 2.08, kw, 0.98, GRAY, "D9D9D9");
    lines(s, x, 2.08, kw, 0.98, [{ t: k[0], s: 8.8, c: MID }, { t: k[1], s: 15, c: i === 2 ? RED : NAVY }, { t: k[2], s: 8, c: MID }], 10, { after: 1 });
  });
  card(s, x2, 3.16, hw, 1.28, P.area.cond.head, P.area.cond.lines, { color: NAVY, size: 9.5 });
  subhead(s, P.size.head, L, 4.56);
  table(s, P.size.table, L, 4.9, CW, [1.7, 2.1, 2.0, 3.93], { rowH: 0.33, fontSize: 9.2, headSize: 9.8 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 11. 양식 목표, 투자, 일정 ----------
{
  const P = D.yangsikPlan;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const lw = 4.6, x2 = L + lw + 0.14, rw = CW - lw - 0.14;
  subhead(s, P.chart.head, L, 1.7, lw);
  box(s, L, 2.06, lw, 2.5, WHITE, "BFBFBF");
  s.addChart(pres.charts.BAR, [{ name: P.chart.series, labels: P.chart.labels, values: P.chart.values }], {
    x: L + 0.05, y: 2.1, w: lw - 0.1, h: 2.42, barDir: "bar", chartColors: P.chart.colors, chartColorsOpacity: 100,
    showValue: true, dataLabelFontFace: F, dataLabelFontSize: 9, dataLabelFontBold: true, dataLabelFormatCode: "#,##0",
    catAxisLabelFontFace: F, catAxisLabelFontSize: 9, catAxisLabelFontBold: true, catAxisOrientation: "maxMin",
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, barGapWidthPct: 60,
  });
  subhead(s, P.target.head, x2, 1.7, rw);
  P.target.rows.forEach((r, i) => {
    const y = 2.06 + i * 0.63;
    box(s, x2, y, 1.25, 0.55, NAVY, NAVY);
    txt(s, x2, y, 1.25, 0.55, r[0], 10, WHITE);
    box(s, x2 + 1.25, y, rw - 1.25, 0.55, WHITE, NAVY, 1);
    lines(s, x2 + 1.3, y, rw - 1.35, 0.55, [{ t: r[1], s: 10.5, c: r[3] ? RED : BLACK }, { t: r[2], s: 8.5, c: MID }], 10, { after: 0 });
  });
  subhead(s, P.sched.head, L, 4.68);
  const n = P.sched.steps.length, sw = (CW - 0.06 * (n - 1)) / n;
  P.sched.steps.forEach((st, i) => {
    const x = L + i * (sw + 0.06);
    s.addShape(pres.shapes.PENTAGON, { x, y: 5.04, w: sw, h: 0.36, fill: { color: st.red ? RED : NAVY }, line: { color: st.red ? RED : NAVY } });
    txt(s, x, 5.04, sw - 0.15, 0.36, st.when, 10.5, WHITE);
    box(s, x, 5.44, sw - 0.02, 0.76, WHITE, st.red ? RED : NAVY, 1);
    lines(s, x + 0.03, 5.44, sw - 0.08, 0.76, st.lines, 9, { after: 1 });
  });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 12. 논의사항 ----------
{
  const P = D.decide;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  table(s, P.table, L, 1.82, CW, [0.6, 2.2, 5.33, 1.6], { rowH: 0.7, fontSize: 10.3, headSize: 11 });
  banner(s, P.banner);
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) { const { applyTheme } = require(THEME_JS); await applyTheme(OUT, THEME); }
  console.log("written", OUT);
})();
