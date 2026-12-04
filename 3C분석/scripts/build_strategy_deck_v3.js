// 아모제 퓨처랩 신규 브랜드 개발 및 사업 확장 전략 (v3) 생성 스크립트
// 원문: 08 수정안(v2), GPT 검토 의견(2026-12-04 사용자 전달), 2026-12-04 사용자 확정 포트폴리오와 조직
// v3 원칙: 상위 전략(배경, 미션, 역할, 포트폴리오) 먼저, 3단계 검증, 표준 모델과 손익 양식, 쉬운 보고서 문장(writing-craft rules-ko.md 8장)
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "09_사업확장전략_v3.pptx";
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
pres.title = "퓨처랩 신규 브랜드 개발 및 사업 확장 전략";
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
    valign: "middle", margin: 0, isTextBox: true, objectName: "headline",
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
      fill: { color: isHead ? NAVY : (c.fill || (isFirst ? GRAY : WHITE)) },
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

// ---------- 1. 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("신규 외식 브랜드 사업전개 전략안", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("파일럿샵 검증과 유닛 표준화를 통한 브랜드 확장", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("2026. 12  아모제 퓨처랩", { x: 1.0, y: 4.35, w: 9.05, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addNotes("v3 (2026-12-04). 바뀐 점: 상위 전략(배경, 퓨처랩 역할, 포트폴리오)을 앞으로, 3단계 검증, 유닛 표준화와 표준 투자비·손익 양식 추가, 향후 추진 방향(본부 시스템 구축 5단계, 조직, 업무 분장) 추가, 컨세션 첫 매장은 부록. 문체와 용어는 사용자 작성 'F&B 프랜차이즈 사업전개 전략안'을 따랐고 '가맹' 표현은 최소화했다. 검증하지 못한 숫자는 [ ].");
}

// ---------- 2. 개요: 자체 브랜드 개발의 필요성 ----------
{
  const s = newSlide("1. 개요", "근거: 자체 브랜드 부재와 입찰 경쟁력 문제는 사용자 확인(2026-11-28). 공항 T2 자사 매장 2곳 손익은 사용자 확인(2026-12-03). 아워홈, 본아이에프 자체 브랜드 확대는 보도 기준. 공항 T1 입점 현황은 검색 확인. 휴게소 직계약 시범은 정책브리핑 2026-10-30.");
  headline(s, "아모제는 컨세션 사업장 운영 기반과 구매 조직을 갖추고 있으나, 입찰과 매장 운영에서 내세울 자체 브랜드가 없어 신규 브랜드 개발이 필요함");
  subhead(s, "자체 브랜드 개발의 필요성");
  const w = 3.11, gap = 0.2, y = 2.15;
  const cols = [
    ["아모제 현황", NAVY, ["공항 등 컨세션 사업장 운영 경험", "대형 매장 운영 인력과 구매 조직", "검증된 브랜드를 자사 사업장에 출점할 기회 보유"]],
    ["보완 과제", RED, ["손님이 대표 메뉴를 보고 찾아오는 자체 브랜드 부재", "공항 T2 자사 매장 2곳은 매출 대비 수익이 발생하지 않음", "CK(센트럴키친) 없음, 신규 브랜드를 로드샵 맛집으로 키운 경험 부족"]],
    ["시장 변화", NAVY, ["아워홈, 본아이에프도 컨세션 자체 브랜드 확대 검토(보도 기준)", "공항 T1에 김치 요리, 쌀국수, 타코, 중식 매장 입점", "휴게소 직계약 시범 8곳(수수료 약 33% → 8~9%)"]],
  ];
  cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    chevron(s, x, y, w, 0.46, c[0], 13, c[1]);
    textBox(s, x, y + 0.56, w, 1.9, c[2].map(t => ({ t, b: true, s: 10.5, after: 6 })), { border: BLACK, valign: "middle" });
  });
  subhead(s, "퓨처랩이 답해야 할 세 가지", L, 4.78);
  table(s, [
    ["질문", "답", "해당 장"],
    ["왜 자체 브랜드를 만드는가", "입찰 제안과 자사 사업장 출점에 내세울 수 있는 아모제만의 브랜드 확보", "1, 3장"],
    ["어떻게 잘되는 브랜드를 계속 만드는가", "파일럿샵에서 맛집으로 자리잡았는지 검증한 뒤 모델샵으로 전환", "2, 5장"],
    ["어떻게 넓히는가", "유닛 표준화와 표준 손익을 갖춘 뒤 직영 확대와 컨세션으로 전개", "5, 7, 8장"],
  ], L, 5.1, CW, [3.0, 5.53, 1.2], { fontSize: 9.5, headSize: 10, rowH: 0.3 });
  banner(s, "입찰에 내세울 자체 브랜드 확보와 로드샵 확장 기반 마련");
}

// ---------- 3. 개요: 파일럿샵에서 모델샵으로 ----------
{
  const s = newSlide("1. 개요", "Pilot Shop / Model Shop 구분은 사용자 작성 'F&B 프랜차이즈 사업전개 전략안' 5쪽의 개념을 아모제 방향에 맞게 옮겼다. 확장처는 2026-12-02 확정 사업 방향 기준.");
  headline(s, "파일럿샵은 브랜드가 맛집으로 자리잡는지 검증하는 매장이며, 다점포 확장을 위해서는 다른 상권에서도 같은 성과를 내는 모델샵으로의 전환이 필요함");
  subhead(s, "다점포 확장을 위한 모델샵 전환의 의미");
  const bw = 3.0, by = 2.15;
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: by, w: bw, h: 1.55, fill: { color: BANNER }, line: { color: BANNER } });
  s.addText([{ text: "Pilot Shop", options: { fontSize: 26, breakLine: true } }, { text: "(파일럿샵)", options: { fontSize: 20 } }], { x: L, y: by, w: bw, h: 1.55, fontFace: F, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true });
  textBox(s, L, by + 1.62, bw, 2.3, [
    { t: "브랜드별 첫 직영 매장", b: true, s: 10.5, after: 5 },
    { t: "대표 메뉴와 콘셉트가 상권에서 통하는지 검증", b: true, s: 10.5, after: 5 },
    { t: "첫해는 매장 조리로 맛을 확정", b: true, s: 10.5, after: 5 },
    { t: "오픈 후 12개월 1차 검증", b: true, c: RED, s: 10.5 },
  ], { border: BLACK, valign: "middle" });
  const mx = L + bw + 0.35;
  s.addShape(pres.shapes.RIGHT_ARROW, { x: L + bw + 0.03, y: by + 0.6, w: 0.3, h: 0.35, fill: { color: RED }, line: { color: RED } });
  s.addShape(pres.shapes.RECTANGLE, { x: mx, y: by, w: bw, h: 1.55, fill: { color: "F8E0E0" }, line: { color: RED, width: 2 } });
  s.addText([{ text: "Model Shop", options: { fontSize: 26, breakLine: true } }, { text: "(모델샵)", options: { fontSize: 20 } }], { x: mx, y: by, w: bw, h: 1.55, fontFace: F, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
  textBox(s, mx, by + 1.62, bw, 2.3, [
    { t: "파일럿샵을 확장 기준 매장으로 재편", b: true, s: 10.5, after: 5 },
    { t: "레시피 정량화, 유닛 표준화, 표준 투자비·손익 산정", b: true, s: 10.5, after: 5 },
    { t: "직영 2호점을 다른 점장, 다른 상권에서 운영해 같은 품질과 손익 확인", b: true, s: 10.5, after: 5 },
    { t: "2차 검증 뒤 확장", b: true, c: RED, s: 10.5 },
  ], { border: RED, valign: "middle" });
  const ex = mx + bw + 0.35, ew = CW - (ex - L);
  s.addShape(pres.shapes.RIGHT_ARROW, { x: mx + bw + 0.03, y: by + 0.6, w: 0.3, h: 0.35, fill: { color: RED }, line: { color: RED } });
  headerBox(s, ex, by, ew, 0.4, "확장 경로", NAVY, 12);
  const dest = [["컨세션 진출", "공항 등 자사 컨세션 사업장 (컨세션사업본부)"], ["직영 확대", "로드샵 직영 추가 출점 (퓨처랩)"], ["점주 운영 매장", "아모제 브랜드를 외부 점주가 투자, 운영. 3차 검증 뒤 검토"]];
  dest.forEach((d, i) => {
    const yy = by + 0.5 + i * 1.12;
    headerBox(s, ex, yy, ew, 0.34, d[0], i === 2 ? MID : BLUE, 11);
    textBox(s, ex, yy + 0.34, ew, 0.68, [{ t: d[1], s: 10 }], { border: BLACK, align: "center", valign: "middle" });
  });
  banner(s, "파일럿샵 검증 후 모델샵 전환을 통한 다점포 확장 기반 구축");
}

// ---------- 4. 퓨처랩 역할 ----------
{
  const s = newSlide("2. 퓨처랩 역할과 사업 전개", "역할 구분은 2026-12-02 확정 사업 방향(퓨처랩: 기획, 파일럿샵, 표준화, 직영 확대와 향후 가맹 / 컨세션사업본부: 컨세션 출점과 운영) 기준. 브랜드 소유권, 레시피 관리 주체, 컨세션 매장 정산 기준은 미정이라 [ ]로 남겼다.");
  headline(s, "퓨처랩은 브랜드 기획부터 파일럿샵 운영, 유닛 표준화까지 맡고, 컨세션 매장 출점과 운영은 컨세션사업본부가 맡는 구조로 역할을 나눠야 함");
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 1.78, w: CW, h: 0.5, fill: { color: GRAY }, line: { color: NAVY, width: 1 } });
  s.addText([{ text: "퓨처랩 미션   ", options: { color: RED } }, { text: "손님이 줄 서는 브랜드를 만들고, 매장이 늘어도 같은 맛과 서비스가 나오도록 표준화함", options: { color: BLACK } }], { x: L, y: 1.78, w: CW, h: 0.5, fontFace: F, fontSize: 13, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
  subhead(s, "조직별 역할 분담", L, 2.42);
  table(s, [
    ["업무", "퓨처랩", "컨세션사업본부", "구매 조직, 경영기획실"],
    ["브랜드 기획, 메뉴 개발", R("주관"), "컨세션 매장용 메뉴 의견 제시", "-"],
    ["파일럿샵 오픈, 운영", R("주관"), "-", "점포 계약, 투자 승인(경영기획실)"],
    ["유닛 표준화, 레시피, 매뉴얼", R("주관"), "컨세션 사업장 주방, 시설 조건 제공", "식자재, OEM(외부 위탁 생산) 업체 선정(구매 조직)"],
    ["직영 확대, 점주 운영 매장", R("주관"), "-", "예산 승인(경영기획실)"],
    ["컨세션 매장 출점, 운영", "브랜드 품질 기준 관리, 초기 공동 운영", R("주관"), "-"],
    ["외부 브랜드 유치(공간임대 입점)", "자체 브랜드와 겹치는 카테고리 협의", R("주관"), "-"],
    ["마르쉐 전환", "메뉴, 콘셉트 개발 [ ]", "매장 운영 [ ]", "전환 일정 [ ]"],
  ], L, 2.76, CW, [2.6, 2.45, 2.45, 2.23], { fontSize: 9.5, headSize: 10.5, rowH: 0.3 });
  s.addText([
    { text: "정리가 필요한 사항   ", options: { color: RED } },
    { text: "브랜드 소유권 [ ], 레시피 관리 주체 [ ], 컨세션 매장 운영 시 퓨처랩 정산 기준(로열티 또는 내부 이전가) [ ]", options: { color: BLACK } },
  ], { x: L, y: 5.72, w: CW, h: 0.6, fontFace: F, fontSize: 10, bold: true, valign: "middle", margin: [4, 6, 4, 6], isTextBox: true, line: { color: RED, width: 0.75 } });
  banner(s, "퓨처랩과 컨세션사업본부의 역할 분담 확정(소유권, 정산 기준 30일 내 보고)");
}

// ---------- 5. 사업 전개 단계 ----------
{
  const s = newSlide("2. 퓨처랩 역할과 사업 전개", "단계 순서는 2026-12-02 확정 사업 방향(③ 직영 확장 → ④ 컨세션)을 시기 순으로 다시 놓은 것으로, 컨세션 진출을 점주 운영 매장 검토보다 앞에 둠(승인 요청). 이유: 자사 사업장이라 출점 속도를 조절할 수 있고, 다점포 지원 조직을 갖출 시간이 필요함(승인 요청). 1년 검증 게이트는 2026-12-02 사용자 판단.");
  headline(s, "파일럿샵 오픈, 모델샵 전환, 컨세션 진출, 직영 확대 순으로 전개하고, 단계마다 검증 기준을 통과한 브랜드만 다음 단계로 넘겨야 함");
  subhead(s, "사업 전개 4단계와 1~3차 검증");
  const w = 2.37, gap = 0.08, y = 2.15;
  const st = [
    ["1. 브랜드 기획,\n파일럿샵 오픈", "2027 / 퓨처랩", ["브랜드 3개 순차 개발", "브랜드별 파일럿샵 1곳", "첫해는 매장 직접 조리"]],
    ["2. 모델샵 전환,\n유닛 표준화", "2028 / 퓨처랩, 구매", ["레시피 정량화, 매뉴얼", "OEM과 CK 중 공급 방식 결정", "직영 2호점 오픈"]],
    ["3. 컨세션 진출", "2029 상반기 / 컨세션사업본부", ["2차 검증 통과 브랜드를 자사 사업장에 출점", "퓨처랩과 초기 공동 운영"]],
    ["4. 직영 확대,\n점주 운영 검토", "2029 하반기 / 퓨처랩", ["로드샵 직영 추가 출점", "3차 검증 뒤 점주 운영 매장 검토", "파일럿샵은 계속 직영"]],
  ];
  st.forEach((v, i) => {
    const x = L + i * (w + gap);
    chevron(s, x, y, w, 0.62, v[0], 11.5);
    textBox(s, x, y + 0.7, w, 1.75, [{ t: v[1], c: BLUE, s: 10, after: 6 }].concat(v[2].map(t => ({ t, b: true, s: 10, after: 4 }))), { border: BLACK, margin: [5, 6, 5, 6] });
  });
  const gates = [
    ["1차 검증", "시장 검증: 대표 메뉴를 보고 손님이 찾아오는가", "파일럿샵 오픈 후 12개월"],
    ["2차 검증", "운영 재현성: 다른 점장, 상권에서도 같은 품질과 손익인가", "직영 2호점 [ ]개월 운영 뒤"],
    ["3차 검증", "확장 사업성: 점주가 운영해도 투자금을 회수하는가", "점주 운영 매장 검토 전 (2호점 실적 모의 산정)"],
  ];
  const gw = 3.11, gg = 0.2, gy = 4.75;
  gates.forEach((g, i) => {
    const x = L + i * (gw + gg);
    headerBox(s, x, gy, 1.0, 1.4, g[0].replace(" ", "\n"), RED, 12);
    textBox(s, x + 1.0, gy, gw - 1.0, 1.4, [{ t: g[1], c: RED, s: 10.5, after: 4 }, { t: g[2], s: 10 }], { border: RED, valign: "middle" });
  });
  banner(s, "검증을 통과한 브랜드만 다음 단계로 넘기는 단계별 전개 원칙 수립");
}

// ---------- 6. 3C 진단 ----------
{
  const s = newSlide("3. 3C 진단", "참고 매장: 후보 콘셉트의 기준이 된 국내 매장. 매장명은 카테고리로만 적었다. 김치 참고 매장 인용은 리뷰 플랫폼 원문. 쌀국수 참고 매장 원문은 \"흑백요리사 출연후 웨이팅 더 심해짐\", \"재방문은 모르겠음\" [원문확인 2026-12-02]. 국밥 참고 매장 분점 반응은 검색요약(원문 확인 필요). 공항 T1은 김치 요리(김치찜 등) 매장으로 김치찌개 전문점은 아님. 오픈업은 국내 카드 결제 기반 추정치. 아모제 휴게소 운영 이력은 확인 필요.");
  headline(s, "아모제는 컨세션 사업장과 구매 조직이 강점이나, 손님이 대표 메뉴를 보고 찾아오는 자체 브랜드가 없어 대표 메뉴 개발과 매장 간 품질 유지가 핵심 과제임");
  const w = 3.11, gap = 0.2, y = 1.78;
  const cols = [
    ["자사 (Company)",
      ["컨세션 사업장 운영 경험과 대형 매장 운영 인력", "구매 조직 보유", "퓨처랩 내부에 김치, 피자, 쌀국수, 중식 메뉴 개발 경험"],
      ["대표 메뉴로 찾아오게 하는 자체 브랜드 부재", "CK(센트럴키친) 없음, 신규 브랜드를 로드샵 맛집으로 키운 경험 부족"]],
    ["경쟁 (Competitor)",
      ["김치찌개와 김치구이를 함께 내세운 전문점, 디트로이트 피자 전문점은 아직 적음(검색 기준)"],
      ["아워홈, 본아이에프도 컨세션 자체 브랜드 확대 검토(보도 기준)", "공항 T1에 김치 요리, 쌀국수, 타코, 중식 매장 입점", "휴게소 직계약 시범(수수료 약 33% → 8~9%)으로 운영사 몫 감소"]],
    ["고객 (Customer)",
      ["김치 참고 매장 리뷰에서 대표 메뉴만 보고 찾아오는 반응: \"점심에 오직 김치찌개만을 먹으러 가도 인정\"(리뷰 원문)"],
      ["국밥 참고 매장 분점은 본점보다 국물이 연하다는 반응(검색 요약)", "쌀국수 참고 매장은 방송 뒤 웨이팅이 늘었으나 재방문은 미지수라는 리뷰"]],
  ];
  cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, y, w, 0.38, c[0], NAVY, 12);
    const lines = [{ t: i === 0 ? "강점" : "유리한 점", c: BLUE, s: 10.5 }]
      .concat(c[1].map(t => ({ t, b: true, s: 9.5, after: 3 })))
      .concat([{ t: i === 0 ? "보완점" : "주의할 점", c: RED, s: 10.5 }])
      .concat(c[2].map(t => ({ t, b: true, s: 9.5, after: 3 })));
    textBox(s, x, y + 0.38, w, 2.82, lines, { border: BLACK, margin: [4, 5, 4, 5] });
  });
  subhead(s, "3C 진단에서 도출한 퓨처랩의 과제", L, 5.07);
  textBox(s, L, 5.4, CW, 0.98, [
    { t: "브랜드마다 손님이 찾아올 이유가 되는 대표 메뉴를 먼저 완성함", b: true, s: 10.5, after: 3 },
    { t: "직영 2호점과 컨세션 매장에서도 파일럿샵과 같은 품질이 나오도록 레시피와 공급 방식을 표준화함", b: true, s: 10.5, after: 3 },
    { t: "방송, SNS 노출보다 재방문율과 대표 메뉴 판매 비중으로 성과를 측정함", b: true, s: 10.5 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "대표 메뉴 완성과 매장 간 품질 유지를 브랜드 개발의 기준으로 설정");
}

// ---------- 7. 브랜드 포트폴리오 ----------
{
  const s = newSlide("4. 브랜드 포트폴리오", "포트폴리오와 후순위는 2026-12-04 사용자 확정. 마르쉐는 아모제의 옛 패밀리레스토랑 이름이라는 검색요약이 있어 가칭 확정 전 상표 확인 필요. 상권, 시간대는 가설. 개발 경험 '있음'은 퓨처랩 내부 노하우 [사용자확인], '아모제 운영'은 오므토토마토, 카페아모제 운영 경험. 와쿠와쿠형은 콘셉트 확인 필요. 국밥은 보류. 멕시칸은 마르쉐의 보울 형태로 흡수(사용자 확정).");
  headline(s, "5개 카테고리에서 브랜드를 하나씩 순차 개발하되, 신규 오픈은 한 해 3개 브랜드 이내로 하고, 점심 오피스 상권이 겹치는 브랜드는 출점 상권을 나눠야 함");
  table(s, [
    ["카테고리", "콘셉트", "주 상권 (가설)", "주 시간대", "퓨처랩 개발 경험", "순서"],
    ["한식", "김치찌개, 김치구이 전문점", "오피스, 주거 상권", "점심 식사, 저녁 술자리", "있음", R("1번 (2027)")],
    ["양식", "디트로이트 피자 & 파스타 패스트캐주얼", "대학가, 몰", "저녁, 주말", "있음", R("2번 (2027)")],
    ["퓨전일식", "오므라이스, 카레, 돈카츠 전문점", "오피스, 몰, 공항", "점심 식사", "아모제 운영 경험", R("3번 (2027)")],
    ["베트남", "쌀국수 전문점 또는 베트남 롤 패스트캐주얼", "오피스 상권", "점심 식사", "있음 (쌀국수)", R("4번 [2028]")],
    ["패스트캐주얼", "마르쉐(가칭): 샐러드, 보울, 멕시칸 보울", "백화점, 오피스", "점심", "아모제 운영 경험", R("카페아모제 전환 (주관 [ ])")],
    ["한식", "솥밥, 철판구이 반상", "오피스, 백화점", "점심, 저녁 식사", "확인 필요", "후순위"],
    ["양식", "캐주얼 패밀리레스토랑(코지하우스형)", "몰, 교외", "주말 가족", "확인 필요", "후순위"],
    ["퓨전일식", "호주 와쿠와쿠형 (콘셉트 확인 필요)", "[ ]", "[ ]", "확인 필요", "후순위"],
    ["중식", "중식 캐주얼", "오피스, 주거 상권", "점심, 저녁", "있음", "후순위"],
  ], L, 1.78, CW, [1.15, 3.1, 1.6, 1.6, 1.08, 1.2], { fontSize: 9.5, headSize: 10, rowH: 0.37, margin: [2, 4, 2, 4] });
  textBox(s, L, 5.62, CW, 0.72, [
    { t: "1번 김치, 3번 퓨전일식, 4번 베트남, 마르쉐는 모두 오피스 점심 수요를 노리므로 파일럿샵 상권을 서로 다른 권역에 둠", b: true, s: 10, after: 3 },
    { t: "마르쉐는 카페아모제와 시티마르쉐를 대체하는 새 패스트캐주얼. 전환 대상 매장과 일정은 확인 필요", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "카테고리별 1개 브랜드, 한 해 신규 3개 이내의 순차 개발 포트폴리오 구성");
}

// ---------- 8. 브랜드 개발 순서 ----------
{
  const s = newSlide("4. 브랜드 포트폴리오",
    "피자 근거: 참고 매장 리뷰 6건, 웨이팅 언급 없음(리뷰 플랫폼 검색, 2026-12). 퓨전일식 근거: 공항 T2 자사 일식 매장(미소정)이 비슷한 메뉴를 판매 중이라 POS로 반응 확인 가능. 쌀국수 근거: 참고 매장 리뷰 48건(방송 효과 포함).\n\n" +
    "콘셉트 문구(가안, 고객 발언 아님)\n김치: 점심엔 김치찌개 한 그릇, 저녁엔 김치구이에 소주\n피자: 네모난 피자, 모서리 치즈가 제일 맛있어\n퓨전일식: 오므라이스 위에 카레, 옆에 돈카츠 한 줄\n쌀국수: 국물부터 마셔 봐, 여기 쌀국수는 달라");
  headline(s, "리뷰 근거와 퓨처랩 개발 경험이 있는 김치 전문점을 2027년 상반기에 먼저 열고, 피자와 퓨전일식은 하반기, 베트남은 [2028]년에 순차 오픈해야 함");
  subhead(s, "브랜드별 점검 기준");
  const cr = ["고객 반응\n(리뷰, 웨이팅)", "경쟁 매장 수", "조리 난이도\n(숙련, 설비)", "상권 중복", "유닛 표준화\n용이성", "컨세션 적합성\n(1인분, 조리 시간)"];
  const cw = 1.55, cg = 0.086;
  cr.forEach((c, i) => headerBox(s, L + i * (cw + cg), 2.12, cw, 0.5, c, BLUE, 9.5));
  const bw = 2.37, bg = 0.08, by = 2.8, bh = 3.55;
  const br = [
    ["1번 한식 김치 전문점", "2027 상반기", ["김치 참고 매장 리뷰에서 김치찌개만 보고 찾아오는 손님 확인", "김치찌개 전문점은 많으나 김치구이를 함께 내세운 저녁 술자리 매장은 적음(검색 기준)"], ["김치찌개는 경쟁 매장이 따라 하기 쉬워 대표 메뉴 맛 차별화 필요"]],
    ["2번 양식 디트로이트 피자", "2027 하반기", ["국내 디트로이트 피자 전문점이 적음(검색 기준)", "도우는 냉동 OEM 검토가 가능한 품목"], ["고객 근거 부족(참고 매장 리뷰 6건)", "90일 현장 조사로 보강하지 못하면 퓨전일식을 2번으로 당기고 피자는 [2028]년으로 연기"]],
    ["3번 퓨전일식", "2027 하반기", ["아모제가 오므라이스 전문점을 운영해 온 경험 보유", "공항 T2 자사 일식 매장 POS로 비슷한 메뉴 판매 확인 가능(로드샵 수요는 별도 확인)"], ["손님 앞 조리 시연이 숙련 인력에 의존", "1번 김치와 점심 손님이 겹쳐 출점 상권 분리 필요"]],
    ["4번 베트남", "[2028]", ["쌀국수 레시피, 공정 노하우 보유", "고객 리뷰 근거가 가장 많음"], ["장시간 육수 조리", "확장 시 육수 OEM 필요", "형태(전문점, 롤) 결정"]],
  ];
  br.forEach((b, i) => {
    const x = L + i * (bw + bg);
    headerBox(s, x, by, bw, 0.5, b[0], i < 3 ? NAVY : MID, 11);
    textBox(s, x, by + 0.5, bw, bh - 0.5, [{ t: b[1], c: BLUE, s: 10, after: 4 }, { t: "선정 이유", c: BLUE, s: 10 }]
      .concat(b[2].map(t => ({ t, b: true, s: 9.5, after: 2 })))
      .concat([{ t: "과제", c: RED, s: 10 }])
      .concat(b[3].map(t => ({ t, b: true, s: 9.5, after: 2 }))), { border: BLACK, margin: [4, 5, 4, 5] });
  });
  banner(s, "김치 우선 준비와 피자 고객 근거 90일 보강을 통한 개발 순서 확정");
}

// ---------- 9. 단계별 검증 기준 ----------
{
  const s = newSlide("5. 검증 기준과 유닛 표준화", "목표값은 모두 [ ]. 웨이팅은 방송, 인플루언서 노출 전후 [ ]주를 뺀다. 외국인 결제 비중은 오픈업으로 볼 수 없어 POS 결제 수단으로 잰다. 3차 검증은 인기 매장이 곧 점주 수익을 뜻하지 않는다는 점(참고 매장 사례)을 반영했다. 점주 매장이 생기기 전이라 직영 2호점 실적을 점주 조건으로 다시 계산하는 모의 손익으로 잰다. 2차 관찰 기간 [ ]개월에 따라 2029년 컨세션 시점이 바뀐다.");
  headline(s, "인기 매장이 곧 확장 성공을 뜻하지 않으므로, 시장 반응(1차), 다른 매장의 품질 재현(2차), 점주 운영 시 수익(3차)을 순서대로 검증해야 함");
  const w = 3.11, gap = 0.2, y = 1.78;
  const g = [
    ["1차 검증: 시장 검증", "파일럿샵 오픈 후 12개월", "대표 메뉴를 보고 손님이 찾아오는가",
      ["평점 네이버 [ ], 구글 [ ] 이상", "재방문율 30일 [ ]%, 90일 [ ]%", "대표 메뉴 판매 비중 [ ]%", "웨이팅 점심 [ ]팀, 저녁 [ ]팀", "매장 영업이익률 [ ]%"], "모델샵 전환, 직영 2호점"],
    ["2차 검증: 운영 재현성", "직영 2호점 [ ]개월 운영 뒤", "다른 점장, 다른 상권에서도 같은 품질과 손익이 나오는가",
      ["2호점 평점, 재방문율, 원가율이 파일럿샵 대비 [ ]% 이내", "파일럿샵 점장, 주방 책임자 없이 [ ]개월 운영", "정량 레시피 완성 메뉴 [ ]%", "OEM 반제품과 매장 조리 블라인드 시식 차이 없음"], "컨세션 진출, 직영 확대"],
    ["3차 검증: 확장 사업성", "점주 운영 매장 검토 전 (2호점 실적 기준)", "2호점 실적을 점주 조건(임차료, 로열티, 공급 마진)으로 다시 계산해도 투자금을 회수하는가",
      ["점주 기준 모의 영업이익률 [ ]%", "모의 투자 회수 기간 [ ]개월 이내", "본사 수익(교육비, 로열티, 필수 품목 공급 마진) [ ]", "SV 등 지원 인력 확보"], "점주 운영 매장 모집"],
  ];
  g.forEach((v, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, y, w, 0.42, v[0], i === 0 ? NAVY : (i === 1 ? BLUE : RED), 12);
    textBox(s, x, y + 0.42, w, 3.15, [
      { t: "시점", c: BLUE, s: 10 }, { t: v[1], s: 10, after: 5 },
      { t: "질문", c: BLUE, s: 10 }, { t: v[2], s: 10, after: 5 },
      { t: "필수 지표", c: BLUE, s: 10 },
    ].concat(v[3].map(t => ({ t, b: true, s: 9.5, after: 2 }))), { border: BLACK, margin: [4, 6, 4, 6] });
    textBox(s, x, y + 3.62, w, 0.4, [{ t: "통과 시 → " + v[4], c: RED, s: 10 }], { fill: GRAY, align: "center", valign: "middle" });
  });
  textBox(s, L, 5.86, CW, 0.52, [{ t: "1차 검증 전 점검: 오픈 3개월 차 초기 지표 점검, 6개월 차 메뉴·가격 1회 조정, 9개월 차 컨세션사업본부와 컨세션용 메뉴 협의", s: 9.5, after: 2 }, { t: "1차 검증 미달 시: 필수 지표 1개 미달은 [ ]개월 연장, 2개 이상 미달은 콘셉트 전환 또는 중단", s: 9.5 }], { border: BLACK, align: "center", valign: "middle" });
  banner(s, "1~3차 검증 지표와 통과 기준 수립(목표값은 30일 내 승인 요청)");
}

// ---------- 10. 유닛 표준화 ----------
{
  const s = newSlide("5. 검증 기준과 유닛 표준화", "모든 값은 파일럿샵 운영 데이터로 채운다. 컨세션형 화기, 배기 조건은 인천공항 입주자 시설공사 가이드북 [원문확인] 기준으로 사업장별 확인. 전기 조리 우선 검토는 판단.");
  headline(s, "브랜드별로 로드샵형, 컨세션형, 백화점·몰형 유닛을 표준화하고, 면적, 주방, 인력, 투자비는 파일럿샵 1년 운영 데이터로 확정해야 함");
  subhead(s, "유닛 표준화 기준표 (브랜드별 작성)");
  table(s, [
    ["항목", "로드샵형", "컨세션형 (공항 등)", "백화점·몰형"],
    ["용도", "파일럿샵, 직영 확대 매장", "컨세션사업본부 출점", "백화점·몰 입점 제안 (주관, 시점 [ ])"],
    ["면적, 좌석 수", "[ ]평, [ ]석", "[ ]평, [ ]석", "[ ]평, [ ]석"],
    ["주방 면적, 설비", "매장 조리 기준 [ ]평", "화기, 배기 조건별 [ ]평 (전기 조리 우선 검토)", "[ ]평"],
    ["메뉴 구성", "대표 메뉴 + [ ]개", "1인분 메뉴 중심 [ ]개", "[ ]개"],
    ["피크 인력 (주방 / 홀)", "[ ]명 / [ ]명", "[ ]명 / [ ]명", "[ ]명 / [ ]명"],
    ["표준 투자비", "[ ]억 원", "[ ]억 원", "[ ]억 원"],
    ["월 손익분기 매출", "[ ]", "[ ]", "[ ]"],
    ["공급 방식", "매장 조리 → OEM 반제품(검토)", "OEM 반제품(검토)", "OEM 반제품(검토)"],
  ], L, 2.12, CW, [2.2, 2.45, 2.7, 2.38], { fontSize: 10, headSize: 10.5, rowH: 0.31 });
  headerBox(s, L, 5.42, 2.2, 0.9, "유닛과 함께\n만드는 문서", NAVY, 11.5);
  textBox(s, L + 2.2, 5.42, CW - 2.2, 0.9, [
    { t: "정량 레시피, 조리 매뉴얼, 오픈 매뉴얼, 운영 매뉴얼(QSC 점검표), 인테리어·간판·VMD 기준, 교육 과정", b: true, s: 10.5, after: 3 },
    { t: "QSC: 품질(Quality), 서비스(Service), 청결(Cleanliness)", s: 9.5, c: MID },
  ], { border: BLACK, valign: "middle" });
  banner(s, "파일럿샵 데이터를 통한 형태별 유닛 표준 수립(김치 초안 2028 상반기)");
}

// ---------- 11. 표준 투자비와 손익 ----------
{
  const s = newSlide("5. 검증 기준과 유닛 표준화", "표 구성은 사용자 작성 'F&B 프랜차이즈 사업전개 전략안' 16쪽의 표준 투자비 항목을 아모제 구조(직영, 컨세션)에 맞게 바꿨다. 공항 T2 자사 매장 손익은 사용자 확인(2026-12-03). 모든 값은 [ ].");
  headline(s, "매출이 나와도 손익이 맞지 않는 매장이 생기지 않도록, 유닛별 표준 투자비와 손익분기점(BEP)을 산정하고 출점 전에 이 기준으로 검토해야 함");
  subhead(s, "표준 투자비 구성", L, 1.78, 4.0);
  table(s, [
    ["구분", "항목"],
    ["개설비", "인테리어, 익스테리어, 간판"],
    ["주방, 초도", "주방 설비, 초도 기물, 초도 식자재, 유니폼"],
    ["점포비", "보증금, 권리금 (컨세션은 해당 없음)"],
    ["기타", "추가 공사, 인허가, 오픈 마케팅"],
  ], L, 2.12, 4.0, [1.15, 2.85], { fontSize: 9.5, headSize: 10, rowH: 0.36 });
  const x2 = L + 4.2, w2 = CW - 4.2;
  subhead(s, "유닛별 손익 양식 (월 기준)", x2, 1.78, w2);
  table(s, [
    ["항목", "로드샵 직영", "컨세션"],
    ["매출", "[ ]", "[ ]"],
    ["식자재 원가율", "[ ]%", "[ ]%"],
    ["인건비율", "[ ]%", "[ ]%"],
    ["임차료 / 수수료", "임차료 [ ]%", "영업요율 [ ]% 또는 최소보장임대료"],
    ["영업이익률", "[ ]%", "[ ]%"],
    ["투자 회수 기간", "[ ]개월", "계약 기간 [ ]년 안"],
    ["퓨처랩 정산", "해당 없음", "로열티 또는 내부 이전가 [ ]%"],
  ], x2, 2.12, w2, [1.6, 1.65, 2.28], { fontSize: 9.5, headSize: 10, rowH: 0.3 });
  textBox(s, L, 4.88, CW, 0.5, [
    { t: "본사 수익 구조(확장 단계): 교육비 [ ], 로열티 [ ]%, 필수 품목 공급 마진 [ ]%. 3차 검증에서 점주 모의 손익과 함께 확인", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  headerBox(s, L, 5.48, 1.6, 0.88, "컨세션\n손익 기준", RED, 11.5);
  textBox(s, L + 1.6, 5.48, CW - 1.6, 0.88, [
    { t: "공항 T2 자사 매장 2곳은 매출 대비 수익이 발생하지 않음", c: RED, s: 10.5, after: 3 },
    { t: "손실을 임대 조건, 인건비, 원가, 매출로 나눈 자료를 받아 컨세션형 손익분기 매출의 기준으로 쓰고, 조건이 맞지 않으면 출점 보류", s: 10 },
  ], { border: RED, valign: "middle" });
  banner(s, "점포별 투자 상한과 누적 손실 상한은 첫 점포 계약 전 승인 요청");
}

// ---------- 12. 운영 원칙 ----------
{
  const s = newSlide("6. 운영 원칙과 공급 체계", "참고 매장 사실은 사용자 확인 사항. 내부 노하우의 출처가 드러나지 않도록 매장명은 카테고리로만 적었다.");
  headline(s, "참고 매장은 직영 본점 매각 뒤 운영이 약해지거나 다점포 확장이 부진해 어려움을 겪었으므로, 파일럿샵 직영 유지와 지원 조직 선구축 원칙을 먼저 정해야 함");
  subhead(s, "참고 매장 사례");
  table(s, [
    ["참고 매장", "있었던 일", "도출한 원칙"],
    ["김치 참고 매장 본점\n피자 참고 매장 본점", "권리금이 높아 직영 본점을 매각한 뒤, 인수 운영자의 운영과 마케팅이 이어지지 못함", R("파일럿샵은 매각하지 않고, 핵심 인력 없이 운영되는지는 직영 2호점에서 먼저 검증")],
    ["중식 참고 매장", "매장 매출은 좋았으나 다점포 확장이 부진해 매장 권리를 매각", R("매장 성과와 확장 성과를 따로 검증하고, 지원 조직을 먼저 갖춤")],
  ], L, 2.12, CW, [1.9, 4.2, 3.63], { fontSize: 10, rowH: [0.34, 0.6, 0.5] });
  subhead(s, "운영 원칙", L, 3.75);
  const pr = [
    ["파일럿샵 직영 유지", "권리금 차익이 생겨도 매각하지 않음"],
    ["지원 조직 선구축", "SV, 오픈 지원, 교육 체계를 갖춘 뒤 점주 운영 매장 검토"],
    ["자체 브랜드 컨세션 1호점 공동 운영", "2차 검증 뒤 출점, 품질 기준은 퓨처랩이 관리"],
    ["첫해는 매장 직접 조리", "맛이 확정되기 전에는 OEM 생산을 맡기지 않음"],
    ["출점은 분기당 1곳", "파일럿샵, 직영 매장, 자체 브랜드 컨세션 매장 합산. 마르쉐 전환 [포함/별도]"],
    ["상품 완성 → 운영 검증 → 마케팅 확대", "3개월 점검을 통과하기 전에는 광고로 손님을 늘리지 않음"],
  ];
  const pw = 3.11, pg = 0.2, ph = 1.0;
  pr.forEach((p, i) => {
    const x = L + (i % 3) * (pw + pg), yy = 4.1 + Math.floor(i / 3) * (ph + 0.1);
    headerBox(s, x, yy, pw, 0.36, p[0], NAVY, 10.5);
    textBox(s, x, yy + 0.36, pw, ph - 0.36, [{ t: p[1], s: 10 }], { border: BLACK, align: "center", valign: "middle" });
  });
  banner(s, "6대 운영 원칙 승인 요청(파일럿샵 매각 금지, 분기당 1곳 출점 등)");
}

// ---------- 13. 공급 체계 ----------
{
  const s = newSlide("6. 공급 체계", "CK 없음, 구매 조직 있음 [사용자확인]. 품목별 판단은 추론. OEM 조건(최소 발주량, 단가, 분할 배합, 비밀유지)은 90일 안에 구매 조직이 확인. OEM은 결정이 아니라 우선 검토 권고.");
  headline(s, "CK가 없는 대신 구매 조직이 있어 OEM 생산을 우선 검토하고, 첫해는 매장 조리로 맛을 확정한 뒤 2028년 상반기에 공급 방식을 결정함");
  table(s, [
    ["품목", "2027 파일럿샵", "2028 표준화 (검토안)", "컨세션 매장", "확인할 점"],
    ["김치 (찌개, 구이용)", "매장 숙성", "김치 베이스 OEM + 매장 최종 배합", "OEM 베이스 + 매장 숙성 매뉴얼", "OEM 업체가 베이스와 최종 배합의 분리 생산을 받는지"],
    ["김치구이, 불고기 양념육", "매장 양념, 직화", "양념육 OEM 또는 매장 조리 유지", "팬 조리 1인분 세트", "직화와 팬 조리의 맛 차이(블라인드 시식)"],
    ["피자 도우", "매장 반죽, 발효", "냉동 도우 OEM 또는 매장 반죽 유지", "냉동 도우 + 전기 오븐", "OEM 품질 차이가 작은 품목으로 판단"],
    ["오므라이스 소스, 카레", "매장 조리", "소스, 카레 베이스 OEM", "OEM 베이스 + 매장 마무리", "조리 시연 숙련도 교육"],
    ["쌀국수 육수 (4번)", "매장 장시간 조리", "육수 OEM(농축, 냉동)", "OEM 필수", R("대표 메뉴 맛을 외부에 맡겨 위험이 가장 큼")],
  ], L, 1.78, CW, [1.75, 1.3, 2.25, 1.98, 2.45], { fontSize: 9.5, rowH: [0.34, 0.46, 0.46, 0.46, 0.46, 0.46], headSize: 10 });
  const by = 4.62, bw = 4.78;
  card(s, L, by, bw, 1.75, "OEM 생산 (우선 검토)", [
    "초기 투자가 적고 구매 조직이 관리 가능",
    "매장 수가 적을 때는 최소 발주량이 수요보다 커 여러 품목을 한 업체에 묶어 협상",
    "핵심 레시피와 최종 배합은 내부 관리, 비밀유지계약 체결",
  ], BLUE);
  card(s, L + bw + 0.17, by, bw, 1.75, "CK 구축 (매장 수가 늘면 재검토)", [
    "예상 생산량, 물류비, 제조원가, 설비 투자비, 가동률을 OEM과 비교해 결정",
    "레시피 보호와 품질 관리에 유리",
    "생산, 품질 조직을 새로 갖춰야 함",
  ], NAVY);
  banner(s, "첫해 매장 조리, 2028년 공급 방식 결정의 단계별 공급 체계 구축");
}

// ---------- 14. 성장 로드맵 ----------
{
  const s = newSlide("7. 성장 로드맵", "모든 시기는 목표(안). 점포 계약, 채용, 예산 승인 뒤 확정. 2027년 브랜드 3개 = 파일럿샵 3곳(브랜드당 1곳). 컨세션사업본부의 [2027]년 4~5월 컨세션 첫 매장은 부록 1.");
  headline(s, "2027년 브랜드 3개와 파일럿샵 3곳을 열고, 2028년 1차 검증과 유닛 표준화, 2029년 상반기 2차 검증을 거쳐 컨세션과 직영 확대로 넓히는 것을 목표로 함");
  table(s, [
    ["구분", "2027", "2028", "2029"],
    ["브랜드 개발", R("3개: 김치 → 피자 → 퓨전일식"), "4번 베트남 오픈 [ ], 마르쉐 전환 [ ]", "후순위 후보 재검토"],
    ["파일럿샵", "3곳 (브랜드당 1곳, 분기당 1곳)", "베트남 1곳, 1차 검증 통과 매장 모델샵 전환", "직영 유지"],
    ["직영 2호점", "-", "김치 1곳 (나머지는 1차 검증 뒤)", "브랜드별 [ ]곳"],
    ["컨세션 자체 브랜드", "-", "준비 (시설 조건, OEM 반제품)", R("김치 1곳 (상반기), 이후 [ ]곳")],
    ["점주 운영 매장", "-", "지원 조직 설계", "3차 검증 뒤 검토 (하반기)"],
    ["검증", "오픈 3개월 점검", "김치 1차 (상반기), 피자·퓨전일식 1차 (하반기)", "김치 2차 (상반기), 김치 3차 모의 손익 (하반기)"],
  ], L, 1.78, CW, [1.85, 2.6, 2.75, 2.53], { fontSize: 10, headSize: 11, rowH: [0.36, 0.5, 0.5, 0.5, 0.5, 0.5, 0.56] });
  textBox(s, L, 5.35, CW, 0.95, [
    { t: "참고", c: BLUE, s: 10.5, after: 2 },
    { t: "[2027]년 4~5월 컨세션 신규 매장은 외부 브랜드 유치안으로 별도 추진(부록 1). 분기당 1곳 출점 원칙은 파일럿샵, 직영 2호점, 자체 브랜드 컨세션 매장을 합산", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "2027 파일럿샵, 2028 표준화, 2029 확장의 3개년 로드맵 수립");
}

// ---------- 15. 향후 추진 방향: 본부 시스템 구축 5단계 ----------
{
  const s = newSlide("8. 향후 추진 방향", "사용자 작성 'F&B 프랜차이즈 사업전개 전략안' 17쪽 '본부 시스템 구축 FLOW'를 퓨처랩 단계에 맞게 옮겼다. 빨간 글씨는 각 단계의 핵심 산출물. 브랜드별로 1번 김치부터 차례로 돌린다.");
  headline(s, "1차 검증을 통과한 브랜드부터 파일럿샵 진단, 전략 수립, 조직 설계, 시스템 정비, 매뉴얼 정비 순으로 다점포 운영 체계를 갖춰야 하며, 첫 대상은 김치 브랜드임");
  subhead(s, "퓨처랩 브랜드 본부 시스템 구축 FLOW (1번 김치 브랜드 기준 일정)");
  const w = 1.89, g = 0.07, y = 2.15;
  const steps = [
    ["STEP 1", "파일럿샵 진단", "2028 상반기", ["파일럿샵 강점, 보완점 진단", R("1차 검증 결과 분석"), "대표 메뉴 판매, 재방문 분석", "운영 이슈와 개선 과제 도출", "손익 구조 진단"]],
    ["STEP 2", "전략 수립", "2028 상반기", ["상권 유형별 출점 전략", "3C → STP 재정립", R("유닛 표준화"), "- SI, 콘셉트 정비", "- 메뉴 구성, 가격 재설계", "- 레시피 정량화", R("→ 모델샵 전환")]],
    ["STEP 3", "조직 설계", "2028", [R("확장 단계 조직 설계"), "필요 인력 포지션 분석", "직무별 업무 분장", "경력직 채용", "성과 평가 지표 수립"]],
    ["STEP 4", "시스템 정비", "2028 하반기", ["출점 상권 기준 수립", "목표 평균 매출 설정", "표준 투자비, BEP 확정", "공급 방식(OEM 또는 CK) 확정과 계약", "조리, 오픈, QSC 매뉴얼 1판", R("직영 2호점 오픈"), R("자체 브랜드 컨세션 1호점 준비")]],
    ["STEP 5", "매뉴얼 정비", "2029", [R("교육 커리큘럼 확립"), R("표준 매뉴얼 완성"), "- 2호점 운영 반영 개정", "- 점주 운영 매장용 보완", "- 인테리어, 간판, VMD", "- 디자인(SI, BI)"]],
  ];
  steps.forEach((st, i) => {
    const x = L + i * (w + g);
    chevron(s, x, y, w, 0.42, st[0], 12.5);
    s.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.5, w: w - 0.1, h: 0.45, fill: { color: GRAY }, line: { color: GRAY } });
    s.addText(st[1], { x, y: y + 0.5, w: w - 0.1, h: 0.45, fontFace: F, fontSize: 12.5, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText(st[2], { x, y: y + 0.98, w: w - 0.1, h: 0.28, fontFace: F, fontSize: 9.5, bold: true, color: BLUE, align: "center", valign: "middle", margin: 0, isTextBox: true });
    textBox(s, x, y + 1.3, w - 0.1, 2.9, st[3].map(t => {
      const o = typeof t === "string" ? { t } : t;
      const sub = o.t.startsWith("- ");
      return { t: sub ? o.t : o.t, c: o.c, b: !sub, s: 9.5, after: 4 };
    }), { valign: "top", margin: [2, 3, 2, 3] });
  });
  banner(s, "브랜드별 본부 시스템 구축을 통한 다점포 확장 기반 완성");
}

// ---------- 16. 향후 추진 방향: 조직 구성 ----------
{
  const s = newSlide("8. 향후 추진 방향", "인원 구성은 2026-12-04 사용자 확정(메뉴 개발 브랜드별 1명, 직영팀장 1명, 바이럴 마케터 1명, 공간·편집 디자인 1명 외주 시작 후 채용, 가맹사업 전개 시 가맹 영업 1명). 조직도 형식은 사용자 작성 전략안 18쪽 참고. 파일럿샵 매장 인력(점장, 주방, 홀)은 매장 인건비로 따로 잡는다. SV는 확장 단계에서 직영팀장 겸임 여부 [ ].");
  headline(s, "브랜드별 메뉴 개발 인력과 직영팀장, 바이럴 마케터를 우선 채용하고, 디자인은 외주로 시작해 사업 규모에 맞춰 채용으로 전환해야 함");
  subhead(s, "퓨처랩 조직 구성 (안)");
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 2.12, w: 7.2, h: 0.4, fill: { color: BLACK }, line: { color: BLACK } });
  s.addText("퓨처랩 (사업부장)", { x: L, y: 2.12, w: 7.2, h: 0.4, fontFace: F, fontSize: 12.5, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.RECTANGLE, { x: L + 7.35, y: 2.12, w: CW - 7.35, h: 0.4, fill: { color: "F4B183" }, line: { color: "F4B183" } });
  s.addText("협업 조직", { x: L + 7.35, y: 2.12, w: CW - 7.35, h: 0.4, fontFace: F, fontSize: 12.5, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
  const teams = [
    ["메뉴 개발", ["김치 1명", "피자 1명", "퓨전일식 1명", "베트남 1명 (2028)", "마르쉐 [ ]"], "2027 채용", NAVY],
    ["직영 운영", ["직영팀장 1명", "파일럿샵 점장 (매장 인력)"], "2027 채용", NAVY],
    ["마케팅", ["바이럴 마케터 1명"], "2027 채용", NAVY],
    ["디자인", ["공간·편집 디자인 1명"], "외주 → 채용", MID],
    ["사업 개발", ["가맹 영업 1명"], "확장 단계", MID],
  ];
  const tw = 1.38, tg = 0.075;
  teams.forEach((t, i) => {
    const x = L + i * (tw + tg);
    headerBox(s, x, 2.68, tw, 0.4, t[0], t[3], 11.5);
    textBox(s, x, 3.12, tw, 0.3, [{ t: t[2], c: t[3] === NAVY ? RED : MID, s: 9.5 }], { align: "center", valign: "middle", margin: 0 });
    textBox(s, x, 3.46, tw, 1.55, t[1].map(v => ({ t: v, s: 9.5, after: 4 })), { border: BLACK, align: "center", valign: "middle", margin: [3, 2, 3, 2] });
  });
  const cx = L + 7.35, cw2 = CW - 7.35;
  [["구매 조직", "식자재, OEM 업체"], ["컨세션사업본부", "컨세션 출점, 운영"], ["경영기획실", "점포 계약, 투자 승인, 인사"]].forEach((c, i) => {
    const yy = 2.68 + i * 0.8;
    headerBox(s, cx, yy, cw2, 0.34, c[0], "C55A11", 10.5);
    textBox(s, cx, yy + 0.34, cw2, 0.38, [{ t: c[1], s: 9.5 }], { border: BLACK, align: "center", valign: "middle", margin: 0 });
  });
  table(s, [
    ["단계", "인원", "구성"],
    ["2027 시작 조직", "6명 + 디자인 외주", "메뉴 개발 3명(김치, 피자, 퓨전일식), 직영팀장 1명, 바이럴 마케터 1명, 사업부장"],
    ["2028 표준화 단계", "[ ]명", "베트남 메뉴 개발 1명, 운영 지원(SV, 교육) [ ]명, 디자인 채용 전환 검토, 마르쉐 개발 인력 [ ]"],
    ["2029 확장 단계", "[ ]명", "가맹 영업 1명, SV [ ]명(직영팀장 겸임 여부 결정)"],
  ], L, 5.16, CW, [1.85, 1.9, 5.98], { fontSize: 9.5, headSize: 10, rowH: 0.29 });
  banner(s, "메뉴 개발, 직영 운영, 마케팅 핵심 인력 중심의 조직 구성");
}

// ---------- 17. 향후 추진 방향: 업무 분장 ----------
{
  const s = newSlide("8. 향후 추진 방향", "업무 분장 형식은 사용자 작성 전략안 19쪽 참고. 퓨처랩 인원 구성에 맞춰 다시 짰다.");
  headline(s, "조직이 작은 만큼 직무별 업무 분장을 처음부터 명확히 정해, 브랜드 3개를 동시에 운영해도 책임이 겹치거나 빠지지 않게 해야 함");
  subhead(s, "퓨처랩 직무별 업무 분장");
  const left = [
    ["메뉴 개발\n(브랜드별)", "메뉴 개발\n레시피 정량화\n조리 교육", ["대표 메뉴 개발과 메뉴 리뉴얼", "정량 레시피, 조리 매뉴얼 작성", "원가율 관리, 구매 조직과 식자재 선정", "OEM 반제품 품질 확인(블라인드 시식)", "오픈 조리 교육과 현장 지원"]],
    ["직영 운영\n(직영팀장)", "파일럿샵 운영\nQSC 관리\n손익 관리", ["파일럿샵 상권 선정, 점포 계약(경영기획실 협업)", "오픈 세팅, QSC 점검과 운영 매뉴얼 구축", "매출, 손익(BEP) 분석과 검증 지표 집계", "점장, 직원 채용과 교육", "직영 2호점, 자체 브랜드 컨세션 1호점 오픈 지원"]],
  ];
  const right = [
    ["마케팅\n(바이럴)", "바이럴\n리뷰 관리", ["대표 메뉴 중심 SNS, 리뷰 채널 운영", "오픈 시 상권 안내, 지역 매장 마케팅(LSM)", "인플루언서, 체험단은 3개월 점검 통과 뒤 집행", "리뷰, 재방문 지표 분석"]],
    ["디자인\n(외주 → 채용)", "브랜딩\n공간 디자인", ["BI, SI 개발", "인테리어, 간판, VMD 기준 수립", "메뉴판, 홍보물 등 편집 디자인", "현장 공사 감리 지원"]],
  ];
  const drawSide = (rows, x, w) => {
    const body = [["직무", "업무", "세부 업무"]].concat(rows.map(r => [r[0], r[1], { lines: r[2].map(t => ({ t, b: true })) }]));
    table(s, body, x, 2.12, w, [1.05, 1.1, w - 2.15], { fontSize: 9.5, headSize: 10, rowH: [0.34, 1.55, 1.55], center: false });
  };
  drawSide(left, L, 4.78);
  drawSide(right, L + 4.95, CW - 4.95);
  textBox(s, L, 5.65, CW, 0.7, [
    { t: "사업부장: 사업 계획, 검증 지표 기준 수립과 통과 판단, 경쟁 브랜드 벤치마킹, 협력업체 발굴, 컨세션사업본부·경영기획실 협의", b: true, s: 10, after: 2 },
    { t: "사업 개발(확장 단계, 가맹 영업 1명): 출점 상권 분석, 점주 상담과 계약", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "직무별 업무 분장 확정을 통한 소수 정예 운영 체계 구축");
}

// ---------- 18. 리스크 및 대응 ----------
{
  const s = newSlide("9. 리스크 및 대응", "피자 근거: 참고 매장 리뷰 6건(2026-12 검색). 3개 오픈과 검증이 2027년 하반기에 겹치는 부담은 판단.");
  headline(s, "가장 큰 리스크는 피자의 고객 근거 부족과 2027년 하반기에 몰리는 오픈 일정이며, 리스크마다 확인 시점과 대응 방안을 미리 정해 두어야 함");
  table(s, [
    ["리스크", "확인 시점", "대응 방안"],
    ["피자 고객 근거 부족 (참고 매장 리뷰 6건, 웨이팅 언급 없음)", "90일", "현장 조사로 보강하지 못하면 퓨전일식을 2번으로 당기고 피자는 [2028]년으로 미룸"],
    ["2027년 하반기에 피자, 퓨전일식 오픈과 김치 점검이 겹침", "2027 상반기", "1번 김치 오픈 3개월 점검 결과를 보고 3번 퓨전일식 오픈 시점 확정"],
    ["직영팀장 1명이 파일럿샵 3곳 오픈, 운영을 함께 맡음", "2027 하반기", "파일럿샵 점장을 오픈 [ ]개월 전 채용, 2028년 운영 지원 인력 [ ]명"],
    ["퓨전일식 조리 시연 숙련 인력 확보", "2027 상반기", "시연 메뉴를 줄인 기본형으로 먼저 열고 숙련 인력 확보 뒤 시연 확대"],
    ["베트남 육수 장시간 조리, OEM 의존", "2028", "파일럿샵 매장 조리로 맛 확정 뒤 육수 OEM 블라인드 시식으로 판단"],
    ["OEM 조건 불충족 (최소 발주량, 레시피 보호)", "2028 상반기", "2호점은 매장 조리로 열고, 자체 브랜드 컨세션 진출은 공급 방식 확정 뒤로 미루며, CK 검토를 앞당김"],
    ["1차 검증 미달", "오픈 후 12개월", "필수 지표 1개 미달 → [ ]개월 연장, 2개 이상 → 콘셉트 전환 또는 중단"],
    ["투자, 누적 손실", "첫 점포 계약 전", "점포별 투자 상한 [ ]억 원, 누적 손실 상한 [ ], 철수 기준 사전 승인"],
    ["컨세션 손익", "출점 전", "손익분기 매출과 임대 조건이 맞지 않으면 출점 보류"],
  ], L, 1.78, CW, [3.6, 1.35, 4.78], { fontSize: 9.5, headSize: 10.5, rowH: [0.34, 0.5, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44, 0.4] });
  banner(s, "리스크별 확인 시점과 대응 방안 사전 확정");
}

// ---------- 19. 의사결정 요청 ----------
{
  const s = newSlide("10. 의사결정 요청", "오늘 결정 요청 다섯 가지: 퓨처랩 역할, 브랜드 순서, 검증·운영 원칙, 전개 순서, 2027 조직. 정해진 시점에 다시 올릴 두 가지: 투자 상한, 마르쉐 전환.");
  headline(s, "의사결정 사항 7건 중 퓨처랩 역할, 브랜드 순서, 검증 원칙, 전개 순서, 2027년 조직 5건은 오늘 결정이 필요하고, 투자 상한과 마르쉐 전환은 별도 보고함");
  table(s, [
    ["구분", "안건", "권고안", "시점"],
    ["사업 방향", "퓨처랩 역할", "브랜드 기획, 파일럿샵, 유닛 표준화, 직영 확대는 퓨처랩, 컨세션 출점·운영은 컨세션사업본부", R("오늘")],
    ["브랜드", "개발 순서", "2027년 김치 → 피자 → 퓨전일식, [2028]년 베트남. 피자 근거를 90일 안에 보강하지 못하면 피자는 [2028]년. 중식, 반상 등은 후순위", R("오늘")],
    ["운영 원칙", "검증과 직영 유지", "1차, 2차, 3차 검증을 통과해야 다음 단계로 진행. 파일럿샵은 매각하지 않음", R("오늘")],
    ["사업 확장", "전개 순서", "자체 브랜드 컨세션 진출(2029 상반기)을 점주 운영 매장 검토(2029 하반기)보다 먼저 진행. 부록 1의 외부 브랜드 유치와는 별개", R("오늘")],
    ["조직", "2027 퓨처랩 조직", "메뉴 개발 3명, 직영팀장 1명, 바이럴 마케터 1명 채용, 디자인은 외주로 시작", R("오늘")],
    ["투자", "투자 상한, 철수 기준", "점포별 투자 상한 [ ]억 원, 누적 손실 상한 [ ]", "첫 점포 계약 전"],
    ["포트폴리오", "마르쉐 전환", "카페아모제, 시티마르쉐를 마르쉐로 전환하는 대상 매장, 일정, 주관 조직", "[ ]"],
  ], L, 1.78, CW, [1.25, 1.75, 5.38, 1.35], { fontSize: 11, headSize: 11.5, rowH: [0.4, 0.62, 0.58, 0.58, 0.62, 0.58, 0.54, 0.58] });
  banner(s, "승인 시 30일 안에 검증 지표, 투자 상한, 조직안, 소유권·정산 기준 보고");
}

// ---------- 20. 90일 실행 과제 ----------
{
  const s = newSlide("11. 90일 실행 과제", "착수 2026-12-04 기준 90일 끝은 2027-03-04. 승인일에 따라 보고 월이 바뀐다. 메뉴 개발 담당은 같은 90일 안에 채용하므로 시제품은 사업부장이 주관하고 합류 뒤 인계.");
  headline(s, "90일 안에 1번 김치 브랜드의 점포 계약과 핵심 인력 채용을 마치고, 피자 고객 근거 보강과 품목별 OEM 업체 조사를 함께 진행해야 함");
  const bw = 4.78, y = 1.78;
  card(s, L, y, bw, 4.55, "90일 안에 완료할 과제", [
    "1번 김치 대표 메뉴 시제품 확정 (매장 조리 기준) / 사업부장, 김치 메뉴 개발 담당",
    "김치 파일럿샵 상권 선정, 점포 계약, 주방 설계 / 사업부장, 경영기획실",
    "메뉴 개발(김치, 퓨전일식), 직영팀장, 바이럴 마케터 채용. 피자 담당은 피자 결정 뒤 / 사업부장",
    "디자인 외주 업체 선정, 김치 BI 착수 / 사업부장",
    "검증 지표 정의서 (30일) / 사업부장",
    "투자 상한, 철수 기준 초안 (30일) / 경영기획실",
    "브랜드 소유권, 정산 기준, 2027 조직안 (30일) / 경영기획실, 사업부장",
  ], RED, { size: 11.5, after: 12, border: RED });
  card(s, L + bw + 0.17, y, bw, 4.55, "90일 안에 조사, 검토할 과제", [
    "피자 고객 근거 보강 (참고 매장 현장, 리뷰) / 사업부장",
    "퓨전일식 반응 확인 (공항 자사 일식 매장 POS) / 컨세션사업본부 협조",
    "품목별 OEM 후보, 최소 발주량, 단가 비교표 / 구매 조직",
    "유닛 표준화 기준표와 표준 손익 양식 (값은 운영 뒤) / 사업부장",
    "컨세션 사업장 주방 조건표, 공항 T2 2곳 손익 구조 자료 / 컨세션사업본부",
    "마르쉐 전환 대상 매장, 계약 현황 확인 / [주관 조직]",
    "[2027]년 4~5월 컨세션 신규 매장 외부 브랜드 후보 / 컨세션사업본부",
  ], NAVY, { size: 11.5, after: 12 });
  banner(s, "90일 결과와 피자 진행 여부는 2027년 [3]월에 보고");
}

// ---------- 21. 부록 1. 컨세션 첫 매장 ----------
{
  const s = newSlide("부록 1. [2027]년 4~5월 컨세션 신규 매장",
    "근거: 자사 공항 매장(자문밖, 미소정)은 매출 대비 수익이 발생하지 않음 [사용자확인 2026-12-03]. 대표 메뉴 부족, 외국인 유입 경로 부족, 메뉴 완성도와 공항 종사자 재방문, 간접 경쟁인 아모제 공항 직원 급식은 사용자 진단. 두 매장은 근거 자료로만 쓰며 개선 과제는 이 보고 범위 밖.\n" +
    "확인 필요: 4~5월의 연도, 사업장과 면적, 브랜드 주체. 외부 브랜드 공간임대 조건은 [ ].\n" +
    "외부 브랜드 카테고리: 자체 포트폴리오와 겹치는 쌀국수(4번 베트남), 멕시칸(마르쉐)은 피하는 것을 권고. 기존에 거론된 외부 후보와 겹치므로 사용자 확인 필요.");
  headline(s, "[2027]년 4~5월 컨세션 신규 매장은 자체 브랜드가 검증 전이므로 외부 브랜드 유치가 적합하며, 매출 목표보다 손익분기 매출부터 설계해야 함");
  subhead(s, "신규 매장 설계에 반영할 점 (공항 T2 자사 매장 2곳)", L, 1.75);
  const facts = [
    ["고객 방문 동기", "목적 방문을 이끌 대표 메뉴 부족"],
    ["외국인 고객", "유입 경로와 판매 채널 부족. 해외 카드 결제는 POS로 확인 필요"],
    ["공항 종사자", "재방문 수요 확보 미흡(현장 판단, 측정 전). 간접 경쟁은 아모제 공항 직원 급식"],
    ["손익", "매출 대비 수익이 발생하지 않음"],
  ];
  const fw = 2.37, fg = 0.08;
  facts.forEach((f, i) => {
    const x = L + i * (fw + fg);
    headerBox(s, x, 2.08, fw, 0.3, f[0], i === 3 ? RED : NAVY, 10.5);
    textBox(s, x, 2.38, fw, 0.66, [{ t: f[1], s: 9.5 }], { border: BLACK, valign: "middle", align: "center" });
  });
  subhead(s, "[2027]년 4~5월 컨세션 신규 매장 운영안 (사업장 [ ], 면적 [ ])", L, 3.12);
  table(s, [
    ["구분", "1안. 외부 브랜드 유치 (권고)", "2안. 신규 브랜드 공항 우선 오픈", "3안. 김치 브랜드 공항형 동시 개발"],
    ["방식", "외부 브랜드가 공간임대로 입점해 직접 운영", "파일럿샵보다 공항에서 먼저 열고 공항에서 1차 검증", "로드샵과 공항형을 함께 개발"],
    ["검증 원칙", R("유지. 자체 브랜드는 2차 검증 뒤 입점"), "1차 검증 없이 컨세션에 들어감", "1차 검증 전에 공항 매장을 엶"],
    ["운영 부담", "의향 확인부터 오픈까지 [ ]개월", "김치 파일럿샵과 같은 분기에 열어 인력 분산", "공항은 OEM 반제품이 필요해 첫해 매장 조리 원칙의 예외"],
    ["손익", "받는 임대료와 공항에 내는 임대료의 차이로 결정. 조건 [ ](판단)", "공항 손익 구조를 그대로 부담", "공항 손익 부담, 개발 인력 분산"],
    ["선행 조건", "입점 의향이 있는 후보 확보", "공항용 검증 기준(손익분기, 해외 결제 비중)", "퓨처랩 인력 [ ]명 추가"],
    ["브랜드 자산", "아모제에 쌓이지 않음", "쌓임", "쌓임"],
  ], L, 3.45, CW, [1.33, 2.8, 2.8, 2.8], { fontSize: 9, headSize: 9.5, rowH: [0.3, 0.38, 0.34, 0.42, 0.4, 0.38, 0.28], margin: [2, 4, 2, 4] });
  banner(s, "외부 브랜드 입점 의향과 손익분기 매출은 컨세션사업본부가 60일 내 확인");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
