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

const path = require("path");
const IMG = (f) => path.join(__dirname, "..", "20261224", "images", "deck", f);
function pic(s, f, x, y, w, h, cap) {
  s.addImage({ path: IMG(f), x, y, w, h });
  s.addShape(RECT, { x, y, w, h, fill: { type: "none" }, line: { color: "7F7F7F", width: 0.5 } });
  if (cap) txt(s, x, y + h + 0.01, w, 0.17, cap, 7.5, MID);
}
// 꼬리표 달린 두 줄 행
function tagRow(s, x, y, w, h, tag, a, b, tagW = 1.0, color = NAVY) {
  box(s, x, y, tagW, h, color === NAVY ? PALE : color, color === NAVY ? PALE : color);
  txt(s, x, y, tagW, h, tag, 9.3, color === NAVY ? NAVY : WHITE);
  box(s, x + tagW, y, w - tagW, h, WHITE, color, 1);
  lines(s, x + tagW + 0.04, y, w - tagW - 0.08, h, b ? [{ t: a, s: 9.6 }, { t: b, s: 8.4, c: MID }] : [{ t: a, s: 9.6 }], 10, { after: 0 });
}

// ---------- 3. 한식 선정 기준: 익숙한 카테고리 × 특이한 방식 ----------
{
  const P = D.hansikFrame;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const mw = 5.5, mx = L + 0.45, my = 2.1, cw = (mw - 0.45 - 0.08) / 2, ch = 1.72;
  subhead(s, P.sub1, L, 1.7, mw);
  // 축 이름
  txt(s, mx, my + ch * 2 + 0.12, cw, 0.22, P.axisX[0], 9.5, MID);
  txt(s, mx + cw + 0.08, my + ch * 2 + 0.12, cw, 0.22, P.axisX[1], 9.5, RED);
  s.addText(P.axisY[0], { x: L, y: my, w: 0.4, h: ch, fontFace: F, fontSize: 9.5, bold: true, color: RED, align: "center", valign: "middle", margin: 0, isTextBox: true, vert: "eaVert" });
  s.addText(P.axisY[1], { x: L, y: my + ch + 0.08, w: 0.4, h: ch, fontFace: F, fontSize: 9.5, bold: true, color: MID, align: "center", valign: "middle", margin: 0, isTextBox: true, vert: "eaVert" });
  P.cells.forEach((c, i) => {
    const x = mx + (i % 2) * (cw + 0.08), y = my + Math.floor(i / 2) * (ch + 0.08);
    box(s, x, y, cw, ch, c.target ? "FFF2CC" : (c.dim ? GRAY : WHITE), c.target ? RED : "A6A6A6", c.target ? 2 : 0.75);
    lines(s, x + 0.06, y + 0.04, cw - 0.12, ch - 0.08,
      [{ t: c.head, s: 11.5, c: c.target ? RED : (c.dim ? MID : BLACK) }].concat(c.lines.map((t) => ({ t, s: 9.2, c: c.dim ? MID : BLACK }))), 10, { after: 3 });
  });
  const x2 = L + mw + 0.18, w2 = CW - mw - 0.18;
  subhead(s, P.sub2, x2, 1.7, w2);
  P.ways.forEach((r, i) => tagRow(s, x2, 2.1 + i * 0.78, w2, 0.7, r[0], r[1], r[2], 1.05));
  headerBox(s, x2, 5.26, w2, 0.3, P.say.head, RED, 10.5);
  box(s, x2, 5.56, w2, 0.62, WHITE, RED, 1);
  lines(s, x2 + 0.05, 5.56, w2 - 0.1, 0.62, P.say.lines, 9.8, { after: 1 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 한식 4개 카테고리 : 잘되는 브랜드 ----------
{
  const P = D.hansikHot;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const gap = 0.1, w = (CW - gap * 3) / 4;
  P.cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    s.addShape(RECT, { x, y: 1.7, w, h: 0.4, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([{ text: c.no + " ", options: { color: GOLD } }, { text: c.name, options: { color: WHITE } }],
      { x, y: 1.7, w, h: 0.4, fontFace: F, fontSize: 11.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
    box(s, x, 2.13, w, 0.5, GRAY, "D9D9D9");
    lines(s, x + 0.03, 2.13, w - 0.06, 0.5, [{ t: c.trendHead, s: 8.3, c: MID }, { t: c.trend, s: 9.3, c: RED }], 9, { after: 0 });
    c.brands.forEach((r, k) => {
      const y = 2.69 + k * 0.66;
      box(s, x, y, w, 0.6, WHITE, NAVY, 1);
      lines(s, x + 0.04, y, w - 0.08, 0.6, [{ t: r[0], s: 10, c: NAVY }, { t: r[1], s: 8.5 }, { t: r[2], s: 8.2, c: MID }], 9, { after: 0 });
    });
    const by = 2.69 + c.brands.length * 0.66 + 0.02;
    headerBox(s, x, by, w, 0.26, "잘되는 이유", RED, 9.5);
    box(s, x, by + 0.26, w, 6.2 - by - 0.26, WHITE, RED, 1);
    lines(s, x + 0.04, by + 0.26, w - 0.08, 6.2 - by - 0.26, c.why, 9.2, { after: 1 });
  });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 한식 브랜드 제안 4종 ----------
{
  const P = D.hansikProposals;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const gap = 0.1, w = (CW - gap * 3) / 4;
  P.cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    s.addShape(RECT, { x, y: 1.7, w, h: 0.4, fill: { color: c.pick ? RED : NAVY }, line: { color: c.pick ? RED : NAVY } });
    s.addText([{ text: c.no + " ", options: { color: GOLD } }, { text: c.name, options: { color: WHITE } }],
      { x, y: 1.7, w, h: 0.4, fontFace: F, fontSize: 11, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
    pic(s, c.img, x, 2.13, w, 1.1, c.cap);
    box(s, x, 3.42, w, 0.5, c.pick ? "FFF2CC" : GRAY, c.pick ? RED : "D9D9D9");
    txt(s, x + 0.04, 3.42, w - 0.08, 0.5, c.concept, 9.6, RED);
    c.rows.forEach((r, k) => {
      const y = 3.97 + k * 0.56;
      box(s, x, y, 0.62, 0.5, PALE, PALE); txt(s, x, y, 0.62, 0.5, r[0], 8.6, NAVY);
      box(s, x + 0.62, y, w - 0.62, 0.5, WHITE, NAVY, 1);
      lines(s, x + 0.65, y, w - 0.68, 0.5, [{ t: r[1], s: 8.8 }, { t: r[2], s: 8, c: MID }], 9, { after: 0 });
    });
  });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 한식 제안 4종 비교 ----------
{
  const P = D.hansikCompare;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  subhead(s, P.sub);
  const SYM = { 3: "●", 2: "◐", 1: "○" };
  const head = ["브랜드 제안"].concat(P.cols, ["판정"]);
  const rows = [head].concat(P.rows.map((r) => {
    const fill = r.pick === 1 ? "FFF2CC" : (r.pick === 2 ? "E2EFDA" : undefined);
    return [{ t: r.name, fill: r.pick === 1 ? "FFE699" : (r.pick === 2 ? "C6E0B4" : GRAY), s: 9.8 }]
      .concat(r.cells.map((c) => (typeof c === "string" ? { t: c, fill, s: 8.8 } : { t: SYM[c[0]] + " " + c[1], fill, s: 8.8, c: c[0] === 1 ? RED : BLACK })))
      .concat([{ t: r.total, fill, s: 10, c: r.pick === 1 ? RED : BLACK }]);
  }));
  table(s, rows, L, 2.08, CW, [1.45, 1.2, 1.25, 1.25, 1.5, 1.2, 0.93, 0.95], { rowH: 3.3 / rows.length, headSize: 9.8, margin: [1, 3, 1, 3] });
  const y2 = 5.46;
  headerBox(s, L, y2, 1.5, 0.74, P.refer.head, MID, 10);
  box(s, L + 1.5, y2, CW - 1.5, 0.74, WHITE, MID, 1);
  lines(s, L + 1.55, y2, CW - 1.6, 0.74, P.refer.lines, 9.3, { after: 1 });
  note(s, P.legend, 6.27, 8);
  banner(s, P.banner);
}

// ---------- 6. 한식 권고안과 대표 장면 ----------
{
  const P = D.hansikReco;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const iw = 4.5;
  pic(s, "h_hall.jpg", L, 1.72, iw, 2.55);
  const sw = (iw - 0.1) / 3;
  [["h_door.jpg", "돌문과 살창"], ["h_seat.jpg", "정자석 한 칸"], ["h_table.jpg", "점심 한 상"]].forEach((a, i) => pic(s, a[0], L + i * (sw + 0.05), 4.33, sw, 1.3, a[1]));
  txt(s, L, 5.85, iw, 0.18, P.imgNote, 7.5, MID);
  const x2 = L + iw + 0.18, w2 = CW - iw - 0.18;
  box(s, x2, 1.72, w2, 1.0, "FFF2CC", RED, 1.5);
  lines(s, x2 + 0.06, 1.72, w2 - 0.12, 1.0, [{ t: P.scene.copy, s: 16, c: RED }, { t: P.scene.line1, s: 9.8 }, { t: P.scene.line2, s: 9.8 }], 10, { after: 2 });
  P.reasons.forEach((r, i) => tagRow(s, x2, 2.82 + i * 0.6, w2, 0.54, r[0], r[1], r[2], 1.05));
  headerBox(s, x2, 4.66, w2, 0.28, P.absorb.head, BLUE, 10.2);
  box(s, x2, 4.94, w2, 1.24, WHITE, BLUE, 1);
  lines(s, x2 + 0.05, 4.94, w2 - 0.1, 1.24, num(P.absorb.lines), 9.6, { after: 3 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 7. 한식 예상 질문과 답 ----------
{
  const P = D.hansikQA;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const gap = 0.12, w = (CW - gap * 2) / 3;
  P.cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    s.addShape(RECT, { x, y: 1.7, w, h: 0.56, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([{ text: "Q" + (i + 1) + ". ", options: { color: GOLD } }, { text: c.q, options: { color: WHITE } }],
      { x: x + 0.05, y: 1.7, w: w - 0.1, h: 0.56, fontFace: F, fontSize: 11.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
    box(s, x, 2.3, w, 0.5, GRAY, "D9D9D9");
    txt(s, x + 0.05, 2.3, w - 0.1, 0.5, c.a, 10.5, RED);
    box(s, x, 2.86, w, 0.7 * c.rows.length + 0.08, WHITE, NAVY, 1);
    c.rows.forEach((r, k) => {
      const y = 2.92 + k * 0.7;
      box(s, x + 0.07, y + 0.03, 0.78, 0.6, PALE, PALE);
      txt(s, x + 0.07, y + 0.03, 0.78, 0.6, r[0], 9, NAVY);
      txt(s, x + 0.9, y + 0.03, w - 0.95, 0.31, r[1], 9.3, BLACK);
      txt(s, x + 0.9, y + 0.32, w - 0.95, 0.31, r[2], 8.5, MID);
    });
  });
  headerBox(s, L, 5.16, 1.5, 0.98, P.todo.head, RED, 10.5);
  box(s, L + 1.5, 5.16, CW - 1.5, 0.98, WHITE, RED, 1);
  lines(s, L + 1.56, 5.16, CW - 1.62, 0.98, num(P.todo.lines), 9.8, { after: 2 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 양식 시장: 성장 브랜드 ----------
{
  const P = D.yangsikMarket;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const lw = 3.3, x2 = L + lw + 0.14, rw = CW - lw - 0.14;
  subhead(s, P.chart.head, L, 1.7, lw);
  box(s, L, 2.06, lw, 2.5, WHITE, "BFBFBF");
  s.addChart(pres.charts.BAR, [{ name: P.chart.series, labels: P.chart.labels, values: P.chart.values }], {
    x: L + 0.05, y: 2.1, w: lw - 0.1, h: 2.42, barDir: "col", chartColors: P.chart.colors, chartColorsOpacity: 100,
    showValue: true, dataLabelFontFace: F, dataLabelFontSize: 9, dataLabelFontBold: true, dataLabelFormatCode: "#,##0",
    catAxisLabelFontFace: F, catAxisLabelFontSize: 9, catAxisLabelFontBold: true,
    valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, barGapWidthPct: 55,
  });
  subhead(s, P.sub, x2, 1.7, rw);
  table(s, P.table, x2, 2.06, rw, [1.5, 1.75, 1.3, 1.74], { rowH: 0.357, fontSize: 8.8, headSize: 9.5, margin: [1, 3, 1, 3] });
  const y3 = 4.7, hw = (CW - 0.12) / 2;
  card(s, L, y3, hw, 1.46, P.common.head, P.common.lines, { color: BLUE, size: 9.6 });
  card(s, L + hw + 0.12, y3, hw, 1.46, P.risk.head, P.risk.lines, { color: RED, size: 9.6 });
  note(s, P.note, 6.27);
  banner(s, P.banner);
}

// ---------- 브랜드 2개 비교 장 (국내, 일본) ----------
D.yangsikBrands.forEach((P) => {
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  const hw = (CW - 0.16) / 2;
  P.brands.forEach((b, i) => {
    const x = L + i * (hw + 0.16);
    headerBox(s, x, 1.7, hw, 0.34, b.name, NAVY, 12);
    const pw = (hw - 0.08) / 2;
    const ph = 1.25;
    b.imgs.forEach((f, k) => pic(s, f[0], x + k * (pw + 0.08), 2.08, pw, ph, f[1]));
    const ty = 2.08 + ph + 0.22;
    b.rows.forEach((r, k) => tagRow(s, x, ty + k * 0.5, hw, 0.45, r[0], r[1], r[2], 0.95));
    const by = ty + b.rows.length * 0.5 + 0.04;
    headerBox(s, x, by, 0.95, 6.2 - by, b.take.head, RED, 9.8);
    box(s, x + 0.95, by, hw - 0.95, 6.2 - by, WHITE, RED, 1);
    lines(s, x + 1.0, by, hw - 1.05, 6.2 - by, b.take.lines, 9.3, { after: 1 });
  });
  note(s, P.note, 6.27);
  banner(s, P.banner);
});


// ---------- 8. 양식 콘셉트와 대표 장면 ----------
{
  const P = D.yangsikConcept;
  const s = newSlide(P.title, P.notes);
  headline(s, P.headline);
  // 왼쪽 그림: AI 시안(y_scene.jpg)이 있으면 큰 그림 1 + 작은 그림 2, 없으면 사업부 보유 사진 1장 (prep_meeting2_images.py)
  const iw = 4.5, ph = 2.3;
  if (require("fs").existsSync(IMG("y_scene.jpg"))) {
    const mw = 3.0, sw = iw - mw - 0.06, sh = (ph - 0.22) / 2;
    pic(s, "y_scene.jpg", L, 1.72, mw, ph, P.imgs.scene);
    [["y_table_s.jpg", P.imgs.table], ["y_pizza_s.jpg", P.imgs.pizza]].forEach((a, i) => pic(s, a[0], L + mw + 0.06, 1.72 + i * (sh + 0.22), sw, sh, a[1]));
  } else {
    pic(s, "y_table.jpg", L, 1.72, iw, ph, P.imgs.table);
  }
  const x2 = L + iw + 0.18, w2 = CW - iw - 0.18;
  box(s, x2, 1.72, w2, 0.88, "FFF2CC", RED, 1.5);
  lines(s, x2 + 0.06, 1.72, w2 - 0.12, 0.88, [{ t: P.scene.copy, s: 17, c: RED }, { t: P.scene.line1, s: 9.6 }, { t: P.scene.line2, s: 9.6 }], 10, { after: 2 });
  P.reasons.forEach((r, i) => tagRow(s, x2, 2.68 + i * 0.405, w2, 0.375, r[0], r[1], r[2], 0.95));
  subhead(s, P.sub, L, 4.4);
  table(s, P.table, L, 4.73, CW, [1.35, 2.6, 2.6, 3.18], { rowH: 0.29, fontSize: 9.2, headSize: 10 });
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
    const x = L + i * (w + gap), top = 2.34 - i * 0.14, h = 3.86 - top;
    headerBox(s, x, top, w, 0.34, c.head, c.main ? RED : NAVY, 11.5);
    box(s, x, top + 0.34, w, h - 0.34, c.main ? "FFF2CC" : WHITE, c.main ? RED : NAVY, 1.25);
    lines(s, x + 0.06, top + 0.34, w - 0.12, h - 0.34, [{ t: c.price, s: 12.5, c: RED }].concat(c.menus.map((t) => ({ t, s: 9.6 }))).concat([{ t: c.role, s: 8.8, c: MID }]), 10, { after: 2 });
    if (i < 2) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + w + 0.04, y: 2.95, w: gap - 0.08, h: 0.34, fill: { color: MID }, line: { color: MID } });
  });
  // 아래 왼쪽: 메뉴별 노동강도와 1팩 제품화 (12-24 사용자 판단 기준), 오른쪽: 테이블 단가와 운영
  const y2 = 3.98, tw = 6.0, cw2 = CW - tw - 0.12;
  const SYM = { 3: "●", 2: "◐", 1: "○" };
  subhead(s, P.items.head, L, y2, tw);
  const rows = P.items.table.map((r, ri) => r.map((c) => (ri === 0 || typeof c === "string" ? c : { t: SYM[c[0]] + " " + c[1], c: c[0] === 1 ? RED : BLACK })));
  table(s, rows, L, y2 + 0.32, tw, [1.4, 2.25, 0.9, 1.45], { rowH: 0.27, fontSize: 8.8, headSize: 9.3, margin: [1, 3, 1, 3] });
  card(s, L + tw + 0.12, y2, cw2, 6.2 - y2, P.table1.head, P.table1.lines, { color: BLUE, size: 9.2 });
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
  const pw = 2.0, ph = 2.39;
  pic(s, P.space.img[0], L, 2.06, pw, ph);
  const tx = L + pw + 0.08, tw = hw - pw - 0.08, th = (ph - 0.12) / 3;
  P.space.items.forEach((r, i) => {
    const y = 2.06 + i * (th + 0.06);
    headerBox(s, tx, y, tw, 0.24, r[0], NAVY, 9.5);
    box(s, tx, y + 0.24, tw, th - 0.24, WHITE, NAVY, 1);
    lines(s, tx + 0.03, y + 0.24, tw - 0.06, th - 0.24, [{ t: r[1], s: 9.3 }, { t: r[2], s: 8.3, c: MID }], 9, { after: 0 });
  });
  subhead(s, P.area.head, x2, 1.7, hw);
  P.area.kpis.forEach((k, i) => {
    const kw = (hw - 0.16) / 3, x = x2 + i * (kw + 0.08);
    box(s, x, 2.08, kw, 0.98, GRAY, "D9D9D9");
    lines(s, x, 2.08, kw, 0.98, [{ t: k[0], s: 8.8, c: MID }, { t: k[1], s: 15, c: i === 2 ? RED : NAVY }, { t: k[2], s: 8, c: MID }], 10, { after: 1 });
  });
  card(s, x2, 3.16, hw, 1.28, P.area.cond.head, P.area.cond.lines, { color: NAVY, size: 9.3 });
  subhead(s, P.size.head, L, 4.56);
  table(s, P.size.table, L, 4.9, CW, [1.7, 1.6, 2.3, 4.13], { rowH: 0.33, fontSize: 9.2, headSize: 9.8 });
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
  const trh = 2.5 / P.target.rows.length;
  P.target.rows.forEach((r, i) => {
    const y = 2.06 + i * trh, h = trh - 0.06;
    box(s, x2, y, 1.1, h, NAVY, NAVY);
    txt(s, x2, y, 1.1, h, r[0], 10, WHITE);
    box(s, x2 + 1.1, y, rw - 1.1, h, WHITE, NAVY, 1);
    lines(s, x2 + 1.14, y, rw - 1.18, h, [{ t: r[1], s: 10.2, c: r[3] ? RED : BLACK }, { t: r[2], s: 8.2, c: MID }], 10, { after: 0 });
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
  table(s, P.table, L, 1.82, CW, [0.6, 2.2, 5.33, 1.6], { rowH: 0.62, fontSize: 10.3, headSize: 11 });
  banner(s, P.banner);
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) { const { applyTheme } = require(THEME_JS); await applyTheme(OUT, THEME); }
  console.log("written", OUT);
})();
