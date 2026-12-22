// 익숙한 메뉴의 고급화 사례 장 (2026-12-22 사용자 지시: 도넛, 베이글, 찹쌀떡처럼 기존 아이템을 고급화해 성공한 사례 추가. '무엇이 특별한가, 특별하지 않은데 잘될까'에 답함)
// 내용은 premium_cases_data.json. 끼우기는 merge_33/insert_janganok.py <통합본> <새 장> <출력> '4. 5WAY 선정 이유: 예상 질문과 답'
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "40_고급화_사례.pptx";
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
const D = require("./premium_cases_data.json");
{
  const s = newSlide(D.title);
  headline(s, D.headline);
  const rows = D.rows.map((r, ri) => r.map((t, ci) => {
    if (ri === 0) return t;
    if (ci === 0) return { t, fill: r[0] === "식사" ? "D9E2F3" : "FCE4D6" };
    if (ci === 4) return { t, c: RED };
    return t;
  }));
  table(s, rows, L, 1.76, CW, [0.75, 0.85, 1.55, 3.55, 3.03], { fontSize: 10, rowH: 0.46, firstCol: false });
  const ay = 5.1, gap = 0.15, w = (CW - gap) / 2;
  D.apply.forEach((a, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, ay, w, 0.3, "퓨처랩 적용 : " + a[0], RED, 10.5);
    s.addShape(pres.shapes.RECTANGLE, { x, y: ay + 0.3, w, h: 0.82, fill: { color: WHITE }, line: { color: RED, width: 1 } });
    bigText(s, x + 0.08, ay + 0.3, w - 0.16, 0.82, a[1], 10.5, BLACK);
  });
  bigText(s, L, 6.29, CW, 0.19, D.note, 7.5, MID);
  banner(s, D.banner);
}
(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
