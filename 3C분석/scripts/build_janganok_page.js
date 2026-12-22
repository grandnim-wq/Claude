// 장안옥 차별화와 성공 근거 장 (2026-12-22 사용자 지시: 1차 보고서에 추가. 질문 2개: 기존 메뉴인데 차별화가 무엇인가, 진짜 잘될 것인가)
// 내용은 janganok_data.json. 끼우기는 merge_33/insert_janganok.py
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "38_장안옥_차별화_성공근거.pptx";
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
pres.title = "퓨처랩 신규 브랜드 사업계획";
pres.author = "아모제 퓨처랩 전략기획팀";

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

function headline(s, text) {
  s.addText(text, {
    x: 0.4, y: 0.88, w: 10.03, h: 0.8, fontFace: F, fontSize: 14, bold: true, color: BLACK,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "headline",
  });
}

function subhead(s, text, x = L, y = 1.74, w = CW) {
  s.addText(text, {
    x, y, w, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: BLACK, align: "center",
    underline: { style: "sng" }, margin: 0, isTextBox: true,
  });
}

function banner(s, text) {
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 6.5, w: CW, h: 0.5, fill: { color: BANNER }, line: { color: BANNER }, objectName: "banner" });
  s.addText(text, {
    x: L + 0.15, y: 6.5, w: CW - 0.3, h: 0.5, fontFace: F, fontSize: 14, bold: true, color: WHITE,
    align: "center", valign: "middle", margin: 0, isTextBox: true,
  });
}

// lines: 문자열 또는 { t, c(색), s(크기), b(글머리), center }
function runs(lines, base = {}) {
  // 글머리 "/" 대신 번호: 소제목 없는 목록은 1. 2. 3., 소제목(강점, 과제 등) 아래 목록과 "- " 하위 항목은 1) 2) 3)
  // 항목이 하나뿐인 묶음은 번호를 달지 않음
  const items = lines.map(ln => (typeof ln === "string" ? { t: ln } : Object.assign({}, ln)));
  const kind = items.map(o => (o.t.startsWith("- ") ? "sub" : (o.b ? "item" : "head")));
  const group = []; let g = 0;
  kind.forEach((k, i) => { if (k === "head") g += 1; else if (k === "item" && i > 0 && kind[i - 1] === "sub") g += 0; group.push(k === "sub" ? "s" + g + "_" + kind.slice(0, i).filter(x => x === "item").length : "m" + g); });
  const size = {}; group.forEach((key, i) => { if (kind[i] !== "head") size[key] = (size[key] || 0) + 1; });
  const hasHead = kind.includes("head") && kind.some(k => k !== "head");
  const cnt = {};
  return items.map((o, i) => {
    const k = kind[i], key = group[i];
    if (k !== "head") {
      cnt[key] = (cnt[key] || 0) + 1;
      const body = k === "sub" ? o.t.slice(2) : o.t;
      if (size[key] > 1) o.t = (k === "sub" || hasHead ? cnt[key] + ") " : cnt[key] + ". ") + body;
      else o.t = body;
      o.b = false;
    }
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
    x, y, w, h, fontFace: F, valign: opt.valign || "top", align: opt.align || "center",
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
      fill: { color: isHead ? NAVY : (c.fill || (isFirst ? GRAY : WHITE)) },
      align: c.align || "center",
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
  s.addText(text, { x: L, y, w: CW, h: 0.26, fontFace: F, fontSize: size, bold: true, color: MID, margin: 0, isTextBox: true, align: "center", valign: "middle" });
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
    { border: opt.border || BLACK, valign: opt.valign || "middle", align: opt.align || "center", margin: [4, 6, 4, 6] });
}

function bigText(s, x, y, w, h, text, size, color = BLACK, align = "center") {
  s.addText(text, { x, y, w, h, fontFace: F, fontSize: size, bold: true, color, align, valign: "middle", margin: 0, isTextBox: true });
}
const D = require("./janganok_data.json");
{
  const s = newSlide(D.title);
  headline(s, D.headline);
  const gap = 0.15, colW = (CW - gap) / 2;
  D.cols.forEach((c, i) => {
    const x = L + i * (colW + gap);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.74, w: colW, h: 0.46, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText([{ text: "Q" + (i + 1) + ". ", options: { color: "FFC000" } }, { text: c.q, options: { color: WHITE } }],
      { x: x + 0.08, y: 1.74, w: colW - 0.16, h: 0.46, fontFace: F, fontSize: 12.5, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.24, w: colW, h: 0.42, fill: { color: GRAY }, line: { color: "D9D9D9" } });
    bigText(s, x + 0.05, 2.24, colW - 0.1, 0.42, c.a, 12.5, RED);
    const ry = 2.74, n = c.rows.length, boxH = 2.68, rh = (boxH - 0.08) / n, tagW = 0.72;
    s.addShape(pres.shapes.RECTANGLE, { x, y: ry, w: colW, h: boxH, fill: { color: WHITE }, line: { color: NAVY, width: 1 } });
    c.rows.forEach((r, k) => {
      const y = ry + 0.04 + k * rh;
      s.addShape(pres.shapes.RECTANGLE, { x: x + 0.07, y: y + 0.04, w: tagW, h: rh - 0.08, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
      bigText(s, x + 0.07, y + 0.04, tagW, rh - 0.08, r[0], 10.5, NAVY);
      bigText(s, x + tagW + 0.12, y + 0.03, colW - tagW - 0.18, rh * 0.5, r[1], 10.5, BLACK);
      bigText(s, x + tagW + 0.12, y + rh * 0.5 - 0.02, colW - tagW - 0.18, rh * 0.5, r[2], 9, MID);
    });
    const ay = 5.5;
    headerBox(s, x, ay, colW, 0.28, c.applyHead, RED, 10.5);
    s.addShape(pres.shapes.RECTANGLE, { x, y: ay + 0.28, w: colW, h: 0.5, fill: { color: WHITE }, line: { color: RED, width: 1 } });
    s.addText(c.apply.map((t, k) => ({ text: t, options: { breakLine: k < c.apply.length - 1 } })),
      { x: x + 0.05, y: ay + 0.28, w: colW - 0.1, h: 0.5, fontFace: F, fontSize: 10, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  bigText(s, L, 6.31, CW, 0.17, D.note, 7.5, MID);
  banner(s, D.banner);
}
// ---------- 성공 근거 도표 (2026-12-22 사용자 지시: 인포그래픽 느낌의 도표로 성공을 확인하는 장) ----------
{
  const I = D.info, s = newSlide(I.title);
  headline(s, I.headline);
  const g = 0.12, kw = (CW - g * 2) / 3;
  I.kpis.forEach((k, i) => {
    const x = L + i * (kw + g);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.74, w: kw, h: 0.98, fill: { color: i === 0 ? NAVY : GRAY }, line: { color: i === 0 ? NAVY : "BFBFBF", width: 0.75 } });
    bigText(s, x, 1.77, kw, 0.24, k[0], 10, i === 0 ? WHITE : MID);
    bigText(s, x, 1.99, kw, 0.46, k[1], 22, i === 0 ? "FFC000" : RED);
    bigText(s, x, 2.44, kw, 0.24, k[2], 9, i === 0 ? WHITE : MID);
  });
  const cy = 2.84, ch = 2.2, lw = 5.0, rx = L + lw + 0.15, rw = CW - lw - 0.15;
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: cy, w: lw, h: ch, fill: { color: WHITE }, line: { color: NAVY, width: 1 } });
  const c = I.chart;
  bigText(s, L, cy + 0.04, lw, 0.28, c.title, 11, BLACK);
  s.addChart(pres.charts.BAR, [{ name: c.title, labels: c.labels, values: c.values }], {
    x: L + 0.05, y: cy + 0.3, w: lw - 0.15, h: ch - 0.34, barDir: "bar", chartColors: c.labels.map((l, i) => (c.hi.includes(i) ? RED : NAVY)), varyColors: true,
    catAxisLabelFontFace: F, catAxisLabelFontSize: 9, catAxisLabelColor: BLACK, catAxisLabelFontBold: true, valAxisHidden: true,
    valGridLine: { style: "none" }, showValue: true, dataLabelFontFace: F, dataLabelFontSize: 10, dataLabelFontBold: true,
    dataLabelFormatCode: "#,##0", catAxisOrientation: "maxMin", showLegend: false, barGapWidthPct: 40,
  });
  s.addShape(pres.shapes.RECTANGLE, { x: rx, y: cy, w: rw, h: ch, fill: { color: WHITE }, line: { color: NAVY, width: 1 } });
  bigText(s, rx, cy + 0.04, rw, 0.28, "월매출 1.2억원의 구성 (계산)", 11, BLACK);
  I.flow.forEach((f, i) => {
    const y = cy + 0.4 + i * 0.5;
    s.addShape(pres.shapes.RECTANGLE, { x: rx + 0.12, y, w: 0.7, h: 0.4, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
    bigText(s, rx + 0.12, y, 0.7, 0.4, f[0], 10.5, NAVY);
    bigText(s, rx + 0.86, y, rw - 2.0, 0.4, f[1], 10.5, BLACK);
    bigText(s, rx + rw - 1.12, y, 1.0, 0.4, f[2], 12, RED);
  });
  s.addShape(pres.shapes.RECTANGLE, { x: rx + 0.12, y: cy + 1.42, w: rw - 0.24, h: 0.42, fill: { color: NAVY }, line: { color: NAVY } });
  bigText(s, rx + 0.12, cy + 1.42, rw - 0.24, 0.42, I.flowSum, 11.5, WHITE);
  bigText(s, rx, cy + 1.88, rw, 0.26, I.flowSub, 9, MID);
  const ty = 5.16, tw = CW / I.steps.length;
  I.steps.forEach((st, i) => {
    const x = L + i * tw, last = i === I.steps.length - 1, key = i === 1 || last;
    s.addShape(pres.shapes.PENTAGON, { x, y: ty, w: tw - 0.04, h: 0.42, fill: { color: key ? RED : NAVY }, line: { color: key ? RED : NAVY } });
    bigText(s, x, ty, tw - 0.24, 0.42, st[0], 12, WHITE);
    bigText(s, x, ty + 0.46, tw - 0.1, 0.3, st[1], 10.5, key ? RED : BLACK);
  });
  bigText(s, L, 6.31, CW, 0.17, I.note, 7.5, MID);
  banner(s, I.banner);
}
(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
