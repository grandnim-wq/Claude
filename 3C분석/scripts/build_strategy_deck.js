// 아모제 퓨처랩 신규 브랜드 사업전개 전략안 (초안) 생성 스크립트
// 원문: 3C분석/20261202/05_3C시사점.md
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "07_사업전개전략안_초안.pptx";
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
pres.title = "신규 외식 브랜드 사업전개 전략안 (초안)";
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

// ---------- 1. 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("신규 외식 브랜드 사업전개 전략안", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("퓨처랩 노하우로 만드는 브랜드 리스트와 1~3년 성장 방향 (3C 분석 종합)", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("2026. 12  아모제 퓨처랩 전략기획팀", { x: 1.0, y: 4.35, w: 9.05, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("초안", { x: 9.15, y: 4.9, w: 0.9, h: 0.36, fontFace: F, fontSize: 12, bold: true, color: RED, align: "center", valign: "middle", margin: 0, line: { color: RED, width: 1 }, isTextBox: true });
  s.addNotes("초안. 원문은 3C분석/20261202/05_3C시사점.md. 검증하지 못한 숫자는 [ ]로 남겼다.");
}

// ---------- 2. 개요 ----------
{
  const s = newSlide("1. 개요", "원문: 05 한 줄 결론, 요약 2, 3-1. G1은 오픈 후 12개월 맛집화 게이트, G2는 2호 직영점 관찰과 원 운영팀 이탈 테스트로 보는 운영 이전 게이트.");
  headline(s, "아모제는 검증된 브랜드를 받아 줄 컨세션 사업장과 구매 조직, 바로 기획할 수 있는 노하우 후보 5개를 갖고 있습니다. 로드숍에서 줄을 세우고, 사람이 바뀌어도 같은 맛이 나는 체계를 만든 뒤 가맹과 컨세션을 엽니다.");
  subhead(s, "보고 요지");
  const cw = 3.11, gap = 0.2, y = 2.18;
  const items = [
    ["가진 것", "컨세션 사업장, 구매 조직,\n노하우 후보 5개", "검증만 끝나면 자사 사업장에\n바로 넣을 수 있음"],
    ["1기 조합", "김치 브랜드 + 디트로이트 피자\n+ 중식 또는 쌀국수", "세 번째 칸은 90일 안에\n두 가지를 확인하고 결정"],
    ["성장 경로", "로드숍 검증 → 2호점\n→ 컨세션, 가맹", "2027년 3개 오픈,\n2029년 컨세션 첫 유닛과 가맹"],
  ];
  items.forEach((it, i) => {
    const x = L + i * (cw + gap);
    chevron(s, x, y, cw, 0.46, it[0]);
    textBox(s, x, y + 0.56, cw, 1.12, [{ t: it[1], c: RED, s: 12, after: 4 }, { t: it[2], s: 11 }], { border: BLACK, align: "center", valign: "middle" });
  });
  table(s, [
    ["단계", "시기", "하는 일", "다음 단계로 넘어가는 기준"],
    ["① 기획, 파일럿 로드숍", "2027", "3개 브랜드를 분기마다 하나씩 오픈, 매장 조리", { t: "G1: 오픈 후 12개월 맛집화", c: RED }],
    ["② 모델숍, 유닛 표준화", "2028", "레시피 정량화, OEM과 CK 결정, 2호 직영점", { t: "G2: 사람이 바뀌어도 같은 맛", c: RED }],
    ["④ 컨세션 입점", "2029 상반기", "기존 사업장에 첫 유닛, 퓨처랩과 공동 운영", "컨세션 인력만으로 QSC 유지"],
    ["③ 로드숍 확장, 가맹", "2029 하반기", "지원 체계와 필수품목 공급을 갖춘 뒤 모집", "가맹점주 손익, 공급 체계 확정"],
  ], L, 4.08, CW, [2.05, 1.2, 3.68, 2.8], { fontSize: 11, rowH: 0.42 });
  banner(s, "줄을 먼저 세우고, 사람이 바뀌어도 줄이 남는지 확인한 뒤 넓힙니다");
}

// ---------- 3. 사업 방향: 4단계와 게이트 ----------
{
  const s = newSlide("2. 사업 방향", "원문: 05 3-1, 시2. ④ 컨세션 첫 유닛(2029 Q2)이 ③ 가맹(2029 H2)보다 먼저 열린다. 번호는 목표 결론의 번호를 그대로 썼다.");
  headline(s, "검증한 브랜드를 자사 컨세션 사업장에 바로 넣을 수 있다는 점이 아모제의 가장 큰 무기입니다. 다만 맛집화(G1)만으로는 부족해, 운영 이전 게이트(G2)를 하나 더 둡니다.");
  subhead(s, "사업 전개 4단계와 두 개의 게이트");
  const w = 2.37, gap = 0.08, y = 2.18;
  const st = [
    ["① 기획, 파일럿", "2027 / 퓨처랩", "노하우 후보 5개, 법무 확인 완료", "CK가 없어 1년 차는 매장 조리. 주방 면적과 프렙 인력 부담"],
    ["② 모델숍, 표준화", "2028 / 퓨처랩, 구매", "구매 담당 보유, 김치와 도우는 표준화 여지", "OEM과 CK 중 결정. 표준화로 맛이 약해질 위험"],
    ["③ 로드숍 확장, 가맹", "2029 하반기 / 퓨처랩", "컨세션으로 매장 수를 늘릴 수 있어 가맹을 서두를 필요 없음", "가맹 영업, 슈퍼바이저, 점주 지원 조직 신규 구축"],
    ["④ 컨세션 입점", "2029 상반기 / 컨세션사업본부", "기존 사업장은 계약 확인 없이 입점 가능", "OEM 반제품과 주방 조건. 경쟁사도 같은 칸을 노림"],
  ];
  st.forEach((v, i) => {
    const x = L + i * (w + gap);
    chevron(s, x, y, w, 0.46, v[0], 12.5);
    textBox(s, x, y + 0.56, w, 2.45, [
      { t: v[1], s: 11.5, after: 10 },
      { t: "강점", c: BLUE, s: 12 },
      { t: v[2], s: 11.5, after: 10 },
      { t: "과제", c: RED, s: 12 },
      { t: v[3], s: 11.5 },
    ], { border: BLACK, margin: [6, 7, 6, 7] });
  });
  const gy = 5.35, gw = 4.78;
  headerBox(s, L, gy, 0.8, 0.95, "G1", RED, 16);
  textBox(s, L + 0.8, gy, gw - 0.8, 0.95, [{ t: "맛집화 게이트 (①→②)", c: RED, s: 11.5, after: 2 }, { t: "오픈 후 12개월. 평점, 재방문, 시그니처 비중, 노출 효과를 뺀 웨이팅, 매장 수익성", s: 10.5 }], { border: RED, valign: "middle" });
  headerBox(s, L + gw + 0.17, gy, 0.8, 0.95, "G2", RED, 16);
  textBox(s, L + gw + 0.97, gy, gw - 0.8, 0.95, [{ t: "운영 이전 게이트 (②→③④)", c: RED, s: 11.5, after: 2 }, { t: "2호 직영점 관찰, 원 운영팀 없이 운영, 반제품 블라인드 테스트 통과", s: 10.5 }], { border: RED, valign: "middle" });
  banner(s, "③ 가맹과 ④ 컨세션은 모두 G2를 통과한 브랜드로만 엽니다");
}

// ---------- 4. 사업 방향: 본아이에프 대비 ----------
{
  const s = newSlide("2. 사업 방향", "원문: 05 3-6. 본아이에프 쪽 서술 중 검증 방식, 수익원, 특수상권 출점은 검색요약 또는 추론이라 확인 필요.");
  headline(s, "본아이에프는 가맹 브랜드를 특수상권으로 보내고, 아모제는 직영으로 검증한 브랜드를 자사 컨세션 사업장에 넣습니다. 차이는 직영 검증 여부가 아니라 검증 뒤 판로입니다.");
  subhead(s, "본아이에프형과 아모제형 비교");
  table(s, [
    ["항목", "본아이에프형", "아모제형"],
    ["출발점", "인지도 있는 가맹 브랜드 묶음", "컨세션 사업장 운영 기반. 이름으로 찾아오는 자체 브랜드는 아직 없음"],
    ["검증 방식", "직영 검증 뒤 가맹 [확인 필요]", "파일럿 로드숍 12개월(G1) + 2호점 관찰(G2)"],
    ["확장 순서", "가맹 → 특수상권 (가맹점주가 운영)", { t: "로드숍 직영 → 자사 컨세션(안쪽), 직영 추가와 가맹(바깥쪽)", c: RED }],
    ["수익원", "가맹 수익 중심 [확인 필요]", "직영 마진 + 컨세션 마진 + 2029 하반기 이후 가맹 수익"],
    ["강점", "인지도가 점주 모집에서 먼저 작동", "검증 브랜드를 자사 사업장에 바로 입점, 구매와 대형 매장 운영 조직"],
    ["리스크", "특수상권 출점은 공개 자료로 미확인", "사업장 재입찰, 공급 체계 신규 구축, 로드숍 집객 역량"],
  ], L, 2.15, CW, [1.45, 3.3, 4.98], { fontSize: 10.5, rowH: 0.37 });
  const by = 4.95, bw = 4.78;
  headerBox(s, L, by, bw, 0.36, "아모제형이 맞는 이유", BLUE, 12);
  textBox(s, L, by + 0.36, bw, 1.04, [
    { t: "이미 가진 사업장이 확장처. 입찰 없이 ④를 열 수 있음", b: true },
    { t: "컨세션으로 매장을 늘릴 수 있어 가맹을 준비된 뒤에 엶", b: true },
    { t: "인력 풀, 구매 규모, 공사 승인 경험이 ②④에서 쓰임", b: true },
  ], { border: BLACK, fontSize: 10.5, valign: "middle", after: 2 });
  headerBox(s, L + bw + 0.17, by, bw, 0.36, "보완할 지점", RED, 12);
  textBox(s, L + bw + 0.17, by + 0.36, bw, 1.04, [
    { t: "로드숍 줄을 만드는 역량(검색, 리뷰, SNS)은 컨세션과 다름", b: true },
    { t: "자사 사업장은 계약 기간이 있는 발주처 공간", b: true },
    { t: "아워홈, 본아이에프도 같은 칸으로 들어옴", b: true },
  ], { border: BLACK, fontSize: 10.5, valign: "middle", after: 2 });
  banner(s, "검증 뒤 판로를 이미 가졌으니, 가맹은 서두르지 않고 준비된 뒤에 엽니다");
}

// ---------- 5. 3C 진단 ----------
{
  const s = newSlide("3. 3C 진단", "원문: 05 1장 3C 교차 분석표(15칸). 판정 집계: 기회 1(김치 구이 저녁), 차별화 필요 7, 역량 보완 후 기회 3, 근거 보강 후 판단 1(피자 로드숍), 우선순위 낮음 3.");
  headline(s, "고객은 '이 메뉴 하나 먹으러' 가는 집에 줄을 서고, 아모제는 그 브랜드를 받아 줄 사업장을 갖고 있습니다. 빈 시장은 거의 없어, 익숙한 메뉴 안의 한 끗으로 승부해야 합니다.");
  const w = 3.11, gap = 0.2, y = 1.8;
  const cols = [
    ["자사 (Company)", ["컨세션 사업장, 대형 매장 운영 인력, 구매 조직", "퓨처랩 내부 노하우로 바로 기획할 후보 5개"], ["이름으로 찾아오는 자체 브랜드가 아직 없음", "CK 없음. 가맹 조직과 로드숍 집객은 새로 구축"]],
    ["경쟁 (Competitor)", ["김치 찌개+구이 더블 시그니처, 디트로이트 피자 전문점은 선례 소수", "휴게소 직계약 시범으로 브랜드 보유 사업자에 유리한 흐름"], ["아워홈, 본아이에프도 같은 칸으로 진입", "공항은 비교 대상이 이미 있는 채널"]],
    ["고객 (Customer)", ["칭찬의 언어는 \"그동안 먹던 것과 다른 맛\", \"이 메뉴 하나 먹으러\"", "로드숍과 컨세션 고객이 겹치는 조건은 1인 단품, 짧은 제공 시간"], ["방송, 화제로 생긴 줄은 1년 안에 빠짐", "분점에서 \"본점보다 연하다\"는 반응이 반복"]],
  ];
  cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, y, w, 0.42, c[0]);
    const lines = [{ t: "강점", c: BLUE, s: 11 }]
      .concat(c[1].map(t => ({ t, b: true, s: 11, after: 5 })))
      .concat([{ t: "과제", c: RED, s: 11 }])
      .concat(c[2].map(t => ({ t, b: true, s: 11, after: 5 })));
    textBox(s, x, y + 0.42, w, 2.5, lines, { border: BLACK });
  });
  subhead(s, "교차 분석 15칸 판정", L, 4.9);
  const stats = [["1", "기회", RED], ["7", "차별화 필요", NAVY], ["3", "역량 보완 후 기회", NAVY], ["1", "근거 보강 후 판단", NAVY], ["3", "우선순위 낮음", MID]];
  const sw = 1.83, sg = 0.145;
  stats.forEach((st, i) => {
    const x = L + i * (sw + sg);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 5.28, w: sw, h: 1.05, fill: { color: GRAY }, line: { color: GRAY } });
    s.addText(st[0], { x, y: 5.3, w: sw, h: 0.6, fontFace: F, fontSize: 28, bold: true, color: st[2], align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText(st[1], { x, y: 5.9, w: sw, h: 0.38, fontFace: F, fontSize: 11, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  banner(s, "단독 기회는 김치 구이 저녁 한 칸. 1기는 익숙한 메뉴의 한 끗으로 줄을 세웁니다");
}

// ---------- 6. 핵심 시사점 ----------
{
  const s = newSlide("3. 핵심 시사점", "원문: 05 2장 시1~시5. 각 시사점은 3C 중 두 개 이상의 근거로 도출했다.");
  headline(s, "검증한 브랜드를 받아 줄 사업장이 있다는 강점을 살리려면, 로드숍에서 통한 메뉴가 사람과 장소가 바뀌어도 그대로 통해야 합니다. 다섯 가지 시사점이 이 한 문장에서 나옵니다.");
  const rows = [
    ["로드숍과 컨세션의 주인공 메뉴를 같은 1인 메뉴로 만든다", "브랜드마다 오픈 전에 주인공 1인 메뉴를 정하고, 판매 비중, 제공 시간, 리뷰 언급률을 분기 점검 지표로 본다"],
    ["게이트는 둘. 줄을 세웠는가, 사람이 바뀌어도 줄이 남는가", "G1(12개월 맛집화)과 G2(2호점 관찰, 원 운영팀 이탈 테스트)를 따로 두고, 가맹과 컨세션은 G2 뒤에 연다"],
    ["1기는 노하우 축에서 고르고, 기존 자산은 기존 브랜드 정비로", "메뉴 개발이 짧은 후보로 1년 3개 순차 오픈. 오므라이스, 샐러드, 반상은 기존 브랜드 과제와 묶는다"],
    ["차별점은 '사업장이 있다'가 아니라 '로드숍 줄 실적이 있다'", "근거가 가장 두꺼운 김치 브랜드를 먼저 열어 첫 G1 실적을 앞당기고, 실적을 입찰 제안서 양식으로 만든다"],
    ["외부 맛집은 1년 공백을 메울 선택지. 후보가 있어야 쓴다", "90일 안에 외부 쌀국수, 멕시칸 후보와 입점 의향을 확인하고, 자체 1기와 겹치지 않는 카테고리만 들인다"],
  ];
  const y0 = 1.85, rh = 0.83, rg = 0.08;
  rows.forEach((r, i) => {
    const y = y0 + i * (rh + rg);
    headerBox(s, L, y, 0.62, rh, String(i + 1), NAVY, 20);
    textBox(s, L + 0.62, y, 4.05, rh, [{ t: r[0], s: 11.5 }], { border: BLACK, valign: "middle", fill: GRAY });
    textBox(s, L + 4.67, y, CW - 4.67, rh, [{ t: "할 일", c: RED, s: 10.5, after: 1 }, { t: r[1], s: 10.5 }], { border: BLACK, valign: "middle" });
  });
  banner(s, "상품이 먼저, 그다음 매장, 알리기는 3개월 점검을 통과한 뒤에 합니다");
}

// ---------- 7. 노하우 기반 브랜드 리스트 ----------
{
  const s = newSlide("4. 브랜드 리스트", "원문: 05 요약 1, 3-4-1. 상, 중, 하는 세 분석을 종합한 판단[추론]. 노하우 열의 '보유'는 퓨처랩 내부 노하우 [사용자확인]. 모든 후보의 참고 모델 법무 확인은 문제없음 [사용자확인].");
  headline(s, "퓨처랩 내부 노하우로 바로 기획할 수 있는 후보가 5개 있습니다. 1기는 이 안에서 고르고, 나머지 후보는 2기, 외부 유치, 기존 브랜드 정비로 나눠 씁니다.");
  const H = (t) => ({ t, c: RED });
  table(s, [
    ["칸", "브랜드 후보", "컨셉 한 줄 (고객이 할 말)", "맛집화", "컨세션", "가맹", "노하우", "판정"],
    ["한식", "돼지김치찌개, 김치구이", "\"점심엔 김치찌개, 저녁엔 김치구이에 소주.\"", "상", "중상", "상", "보유", H("1기 확정")],
    ["양식", "디트로이트 피자 & 파스타", "\"네모 피자 모서리, 그 바삭한 치즈 때문에 와.\"", "중", "중", "중상", "보유", H("1기 (근거 보강 조건)")],
    ["기타", "중식 캐주얼", "\"짜장 하나 시켰는데 자꾸 생각나네.\"", "중", "중", "중하", "보유", H("1기 조건부 (A안)")],
    ["기타", "쌀국수 캐주얼", "\"여기 쌀국수는 국물이 달라.\"", "상", "중", "중하", "보유", H("1기 조건부 (B안)")],
    ["기타", "멕시칸 패스트캐주얼", "\"해외에서 먹던 그 타코 맛이야.\"", "중", "중상", "상", "보유", "외부 유치 카테고리"],
    ["양식", "오므라이스 + 수제 돈카츠", "\"계란 갈라지는 거 찍고, 돈카츠까지.\"", "중상", "중상", "하", "부분", "2기 후보"],
    ["한식", "국밥 (순대국, 감자탕)", "\"혼자 가도 편한 든든한 국밥 한 그릇.\"", "상", "중상", "하~중", "확인 필요", "2기 후보"],
    ["양식", "샐러드 보울 패스트캐주얼", "\"점심 가볍게, 그래도 배는 부르게.\"", "하", "상", "상", "부분", "카페아모제 전환에 흡수"],
    ["한식", "반상 캐주얼 레스토랑", "\"부모님 모시고 가도 되는 정갈한 한 상.\"", "하~중", "중", "중", "부분", "자문밖 개선에 흡수"],
    ["양식", "캐주얼 다이닝", "\"애들 데리고 스테이크, 파스타 한 번에.\"", "중", "하", "하", "부분", "보류"],
    ["기타", "베트남 롤 패스트캐주얼", "\"5분 만에 들고 나가는 가벼운 한 끼.\"", "하", "상", "상", "확인 필요", "보류"],
  ], L, 1.8, CW, [0.5, 1.95, 2.95, 0.6, 0.6, 0.6, 0.73, 1.8], { fontSize: 9.5, headSize: 10, rowH: 0.355, margin: [2, 4, 2, 4] });
  s.addText("상, 중, 하는 자사, 경쟁, 고객 분석을 종합한 판단입니다. 위 5개 후보가 노하우 보유 후보입니다.", { x: L, y: 6.13, w: CW, h: 0.28, fontFace: F, fontSize: 9.5, bold: true, color: MID, margin: 0, isTextBox: true });
  banner(s, "1기 후보는 노하우 보유 5개 안에서, 근거가 가장 두꺼운 김치 브랜드부터 엽니다");
}

// ---------- 8. 1기 조합 ----------
{
  const s = newSlide("4. 1기 조합", "원문: 05 요약 1 조합표, 5장 Q1. CK가 없다는 확인으로 B의 육수 OEM 부담이 커져 A와 B의 격차가 좁아졌다.");
  headline(s, "한식(김치 브랜드)과 양식(디트로이트 피자)은 고정합니다. 세 번째 칸은 외부 쌀국수 후보와 웍 인력, 두 가지를 90일 안에 확인해 중식과 쌀국수 중에서 정합니다.");
  textBox(s, L, 1.8, CW, 0.45, [{ t: "고정: 한식 돼지김치찌개, 김치구이 전문점  +  양식 디트로이트 피자 & 파스타", s: 12.5 }], { fill: GRAY, align: "center", valign: "middle" });
  const bw = 4.78, y = 2.4;
  headerBox(s, L, y, bw, 0.38, "확인 1. 외부 쌀국수 후보", NAVY, 12);
  textBox(s, L, y + 0.38, bw, 0.55, [{ t: "실제로 들일 후보가 있고, 입점 의향이 있는가", s: 11 }], { border: BLACK, align: "center", valign: "middle" });
  headerBox(s, L + bw + 0.17, y, bw, 0.38, "확인 2. 웍 숙련 인력", NAVY, 12);
  textBox(s, L + bw + 0.17, y + 0.38, bw, 0.55, [{ t: "[ ]명을 오픈 [ ]개월 전까지 구할 수 있는가", s: 11 }], { border: BLACK, align: "center", valign: "middle" });
  const ry = 3.5;
  headerBox(s, L, ry, bw, 0.42, "둘 다 통과 → A안: 김치 + 피자 + 중식", BLUE, 12.5);
  textBox(s, L, ry + 0.42, bw, 1.9, [
    { t: "장점", c: BLUE, s: 11.5 },
    { t: "노하우 후보 3개를 모두 씀", b: true, s: 11 },
    { t: "외부 쌀국수와 함께 컨세션 카드를 늘림", b: true, s: 11 },
    { t: "중식은 CK가 아니라 웍 숙련에 달림", b: true, s: 11, after: 4 },
    { t: "부담", c: RED, s: 11.5 },
    { t: "고객 근거가 얇고, 컨세션 고화력 주방이 가장 까다로움", b: true, s: 11 },
  ], { border: BLACK });
  headerBox(s, L + bw + 0.17, ry, bw, 0.42, "하나라도 막힘 → B안: 김치 + 피자 + 쌀국수", RED, 12.5);
  textBox(s, L + bw + 0.17, ry + 0.42, bw, 1.9, [
    { t: "장점", c: BLUE, s: 11.5 },
    { t: "근거가 두껍고, 맛집화 가능성이 높음", b: true, s: 11 },
    { t: "고객 잠식이 적음", b: true, s: 11, after: 4 },
    { t: "부담", c: RED, s: 11.5 },
    { t: "1년 차 매장에서 장시간 육수 조리", b: true, s: 11 },
    { t: "확장 때 시그니처 육수를 OEM에 맡김 (최소 발주량, 배합 보호)", b: true, s: 11 },
    { t: "외부 쌀국수 유치는 접음", b: true, s: 11 },
  ], { border: BLACK });
  textBox(s, L, 5.95, CW, 0.38, [{ t: "예비안: 피자 근거 보강이 막히면 양식 칸만 오므라이스 + 수제 돈카츠로 바꿉니다", s: 11 }], { fill: GRAY, align: "center", valign: "middle" });
  banner(s, "지금 승인받을 것은 조합이 아니라, 90일 뒤 조합을 정하는 선택 규칙입니다");
}

// ---------- 9. 성장 로드맵 ----------
{
  const s = newSlide("5. 성장 로드맵", "원문: 05 요약 2. 달력 연도는 착수 2026-12 기준 환산. 기타 칸은 중식(A) 또는 쌀국수(B).");
  headline(s, "2027년에 세 브랜드를 분기마다 하나씩 열고, 2028년 맛집화 판정과 표준화를 거쳐, 2029년에 컨세션 첫 유닛과 가맹을 엽니다.");
  const R = (t) => ({ t, c: RED });
  table(s, [
    ["구분", "착수 90일\n(~2027.02)", "2027\n(1년 차)", "2028\n상반기", "2028\n하반기", "2029\n상반기", "2029\n하반기"],
    ["퓨처랩",
      "1기 조합 결정, 김치 브랜드 시그니처 개발, 파일럿 상권",
      { lines: [{ t: "Q2 김치 브랜드", c: RED }, { t: "Q3 기타 칸", c: RED }, { t: "Q4 피자", c: RED }, "모두 매장 조리"] },
      "김치 G1, 모델숍 재편, OEM과 CK 결정(Q2)",
      "김치 2호 직영(Q3), 원 운영팀 이탈 테스트(Q4)",
      "김치 G2(Q1 말), 기타 칸 2호 직영",
      R("가맹 개시(김치부터), 2기 브랜드 기획")],
    ["컨세션\n사업본부",
      "사업장별 주방 조건표",
      "자문밖 찌개 라인 개선 준비, 유닛 조건 초안",
      "입찰 제안서에 로드숍 실적 반영",
      "첫 유닛 준비 (시설 승인, OEM 반제품)",
      R("첫 컨세션 유닛 오픈(Q2), 공동 운영"),
      "다른 사업장, 휴게소 직계약으로 확대"],
    ["외부 맛집\n트랙",
      "외부 쌀국수, 멕시칸 후보와 입점 의향 확인",
      "후보 확보 시 [ ]곳 입점",
      "자체 일정에 맞춰 계약 기간 조정",
      { t: "자체 브랜드와 외부 브랜드 비율 관리", colspan: 3, align: "center" }],
    ["판정",
      "경영진 결정 (조합, 게이트, 투자 상한)",
      "브랜드별 3개월 점검 (평점, 시그니처 비중)",
      R("김치 G1, 기타 칸 G1"),
      R("2호점 관찰, 피자 G1"),
      R("김치 G2"),
      "가맹점주 손익, 컨세션 손익"],
  ], L, 1.8, CW, [1.03, 1.45, 1.45, 1.45, 1.45, 1.45, 1.45], { fontSize: 9.5, headSize: 10.5, rowH: [0.5, 1.12, 0.92, 0.78, 0.82], margin: [3, 4, 3, 4] });
  banner(s, "신규 오픈은 파일럿, 2호점, 컨세션 첫 유닛을 합쳐 분기당 하나로 제한합니다");
}

// ---------- 10. 게이트 ----------
{
  const s = newSlide("5. 게이트 기준", "원문: 05 3-2, 3-1. 목표값은 모두 [ ]. 선택 지표 8개(리뷰 증가, 시그니처 언급률, 부정 키워드, 자발 공유, 목적형 방문, 대기 이탈률, 1인 주문 비중과 제공 시간, 외국인 결제 비중) 중 [ ]개 이상.");
  headline(s, "줄을 세웠는지(G1)와 사람이 바뀌어도 줄이 남는지(G2)를 따로 판정합니다. 가맹과 컨세션은 두 게이트를 모두 통과한 브랜드만 엽니다.");
  const bw = 4.78, y = 1.8;
  headerBox(s, L, y, bw, 0.4, "G1 맛집화 게이트 (오픈 후 12개월)", NAVY, 12.5);
  table(s, [
    ["필수 지표", "목표"],
    ["평점", "네이버 [ ], 구글 [ ] 이상"],
    ["재방문율", "30일 [ ]%, 90일 [ ]%"],
    ["시그니처 주문 비중", "[ ]% 이상"],
    ["노출 효과를 뺀 웨이팅", "점심 [ ]팀, 저녁 [ ]팀"],
    ["매장 수익성", "영업이익률 [ ]%"],
  ], L, y + 0.45, bw, [1.95, 2.83], { fontSize: 10.5, rowH: 0.33, headSize: 10.5 });
  textBox(s, L, 4.5, bw, 0.85, [
    { t: "판정: 필수 전부 + 선택 [ ]개 → 통과", c: RED, s: 10.5 },
    { t: "필수 1개 미달 → 1회 연장, 2개 이상 → 전환, 중단 검토", s: 10.5 },
  ], { fill: GRAY, valign: "middle" });
  const x2 = L + bw + 0.17;
  headerBox(s, x2, y, bw, 0.4, "G2 운영 이전 게이트 (2호점 관찰 뒤)", RED, 12.5);
  table(s, [
    ["조건", "기준"],
    ["사전 조리 방식", "OEM 또는 CK 확정, 반제품 블라인드 통과"],
    ["2호 직영점", "[ ]개월 관찰, 본점 대비 [ ]% 이내"],
    ["원 운영팀 이탈", "[ ]개월 운영, 지표 변화 [ ]% 이내"],
    ["매장 조리 SOP", "정량 레시피 완성 메뉴 [ ]%"],
    ["모델숍", "직영 유지 (권리금 차익이 생겨도 매각 안 함)"],
  ], x2, y + 0.45, bw, [1.5, 3.28], { fontSize: 10.5, rowH: 0.33, headSize: 10.5 });
  textBox(s, x2, 4.5, bw, 0.85, [
    { t: "③ 가맹과 ④ 컨세션 입점은 G2 뒤", c: RED, s: 10.5 },
    { t: "첫 컨세션 유닛은 퓨처랩과 [ ]개월 공동 운영", s: 10.5 },
  ], { fill: GRAY, valign: "middle" });
  const qs = [["3개월", "기준선 점검, 통과 뒤 바이럴"], ["6개월", "시그니처, 가격 수정 1회"], ["9개월", "컨세션사업본부 합류"], ["12개월", "G1 판정"]];
  const qw = 2.37, qg = 0.08;
  qs.forEach((q, i) => {
    const x = L + i * (qw + qg);
    chevron(s, x, 5.5, qw, 0.36, q[0], 11.5);
    s.addText(q[1], { x, y: 5.9, w: qw - 0.15, h: 0.42, fontFace: F, fontSize: 10.5, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
  });
  banner(s, "방송, 화제로 생긴 줄은 빼고 '이 메뉴 하나 먹으러' 오는 줄만 셉니다");
}

// ---------- 11. 운영 원칙 ----------
{
  const s = newSlide("5. 운영 원칙", "원문: 05 3-3, 요약 2 원칙 여섯 가지. 참고 매장 사실은 사용자 확인 사항.");
  headline(s, "참고 매장은 줄을 세우는 데는 성공했고, 이후 매각, 인계, 가맹 단계에서 흔들렸습니다. 이 경험을 다음 단계로 넘어가는 조건으로 바꿔 둡니다.");
  subhead(s, "참고 매장에서 얻은 교훈");
  table(s, [
    ["참고 매장", "있었던 일", "원칙"],
    ["삼산회관 본점\n피자덕후 본점", "높은 권리금에 직영점을 매각, 인수 운영자의 운영과 마케팅 역량이 받쳐 주지 못함", { t: "모델숍은 팔지 않고, 운영 인계는 시험한 뒤에 한다", c: RED }],
    ["미몽 양재점", "매출은 좋았으나 가맹사업이 따라오지 못해 점포 권리를 매각", { t: "매장 매출과 가맹 성공은 다르다. 지원 체계가 먼저다", c: RED }],
  ], L, 2.15, CW, [1.75, 4.3, 3.68], { fontSize: 10.5, rowH: [0.36, 0.62, 0.5] });
  subhead(s, "로드맵을 지키는 원칙 여섯 가지", L, 3.82);
  const pr = [
    ["모델숍 직영 유지", "권리금 차익이 생겨도 팔지 않는다"],
    ["가맹 지원 체계 먼저", "슈퍼바이저, 오픈 지원, 점주 마케팅을 가동한 뒤 모집"],
    ["컨세션도 운영 인계", "첫 유닛은 G2 뒤, 공동 운영, QSC 기준은 퓨처랩"],
    ["1년 차는 매장 조리", "맛이 확정되기 전에 외부 제조로 넘기지 않는다"],
    ["오픈은 분기당 하나", "파일럿, 2호점, 컨세션 첫 유닛을 합쳐서"],
    ["상품 → 매장 → 알리기", "3개월 점검을 통과하기 전에는 유입을 키우지 않는다"],
  ];
  const pw = 3.11, pg = 0.2, ph = 0.98;
  pr.forEach((p, i) => {
    const x = L + (i % 3) * (pw + pg), y = 4.17 + Math.floor(i / 3) * (ph + 0.1);
    headerBox(s, x, y, pw, 0.36, p[0], NAVY, 11.5);
    textBox(s, x, y + 0.36, pw, ph - 0.36, [{ t: p[1], s: 10.5 }], { border: BLACK, align: "center", valign: "middle" });
  });
  banner(s, "흔들린 지점은 운영 주체가 바뀐 순간이었습니다. 그 순간마다 게이트를 둡니다");
}

// ---------- 12. 공급 체계 ----------
{
  const s = newSlide("6. 공급 체계", "원문: 05 3-5. CK 없음, 구매 담당 있음 [사용자확인]. 품목별 판단은 추론. OEM 조건(최소 발주량, 단가, 분할 배합, 비밀유지)은 90일 안에 구매 담당이 확인.");
  headline(s, "1년 차는 매장 조리로 맛을 확정하고, 2028년에 구매 담당이 맡을 수 있는 OEM(분할 배합)으로 옮깁니다. CK는 점포가 [ ]개를 넘는 2029년 이후 다시 봅니다.");
  table(s, [
    ["품목", "2027 파일럿", "2028 표준화", "컨세션", "판단 포인트"],
    ["김치 숙성", "매장 숙성", "OEM 김치 베이스 + 매장 최종 배합", "OEM 베이스 + 매장 숙성 SOP", "범용 OEM 품목, 배합을 나눠 유출 방지"],
    ["김치구이, 불고기", "매장 직화", "OEM 양념육, 초벌 또는 매장 유지", "팬 조리 불고기 세트 + 찌개 1인", "불향 차이는 블라인드로 확인"],
    ["피자 도우", "매장 반죽, 발효", "냉동 도우 OEM 또는 매장 유지", "냉동 도우 + 전기 오븐", "OEM 의존이 가장 낮음"],
    ["중식 소스 (A안)", "매장", "OEM 소스 베이스 (선택)", "OEM 베이스 + 웍 마무리", "맛은 웍 숙련이 정함"],
    ["쌀국수 육수 (B안)", "매장 장시간 조리", "육수 OEM (농축, 냉동)", "OEM 필수", { t: "시그니처를 외부에 맡김, 리스크 최대", c: RED }],
  ], L, 1.8, CW, [1.5, 1.35, 2.35, 2.13, 2.4], { fontSize: 10, rowH: [0.34, 0.44, 0.44, 0.44, 0.44, 0.44] });
  const by = 4.75, bw = 4.78;
  headerBox(s, L, by, bw, 0.38, "OEM 위탁 (2028 권고)", BLUE, 12);
  textBox(s, L, by + 0.38, bw, 1.2, [
    { t: "초기 투자가 작고 구매 담당이 운영", b: true },
    { t: "점포 수가 적을 때 최소 발주량 부담 → 세 브랜드 품목을 묶어 협상", b: true },
    { t: "레시피 유출 → 분할 배합, 비밀유지 계약", b: true },
  ], { border: BLACK, fontSize: 10.5, valign: "middle", after: 3 });
  headerBox(s, L + bw + 0.17, by, bw, 0.38, "CK 구축 (2029 이후 재검토)", NAVY, 12);
  textBox(s, L + bw + 0.17, by + 0.38, bw, 1.2, [
    { t: "레시피 보호와 품질 통제가 쉬움", b: true },
    { t: "투자비 [ ]억, 점포가 적을 때 가동률이 낮음", b: true },
    { t: "생산, 품질 조직을 새로 만들어야 함", b: true },
  ], { border: BLACK, fontSize: 10.5, valign: "middle", after: 3 });
  banner(s, "어느 쪽이든 반제품 블라인드 테스트를 통과해야 2호점과 컨세션으로 갑니다");
}

// ---------- 13. 실행 조건 ----------
{
  const s = newSlide("7. 실행 조건", "원문: 05 4장. 계약 조건, 법무는 별도 확인 불필요 [사용자확인]. 휴게소 직계약 수치는 정책브리핑 2026-10-30 [원문확인].");
  headline(s, "계약과 법무는 걸림돌이 아닙니다. 남은 조건은 주방, 인력, 공급 체계, 투자 기준, 그리고 가맹 조직입니다.");
  table(s, [
    ["점검 항목", "확인된 사실", "전제 조건"],
    ["공항 컨세션", "계약 조건은 별도 확인 불필요. 가스 조리는 금지 아님, 시설은 사전 승인", "후보별 화기, 배기, 전력 조건표"],
    ["휴게소", "직계약 시범 8곳, 수수료 약 33% → 8~9%(관리비 별도)", "시범 결과 확인, G2 통과 브랜드로 응모"],
    ["주방, 설비", "1년 차는 매장 조리라 숙성, 반죽, 육수 공간까지 매장에 필요", "파일럿 상권을 고를 때 주방 조건을 함께 봄"],
    ["인력", "웍 조리사 수급이 가장 어려움, 2028 하반기 인력 부하 최대", "웍 인력 90일 안에 확인, 2호점 인력 2028 Q2 채용"],
    ["공급 체계", "CK 없음, 구매 담당 있음", "2028 Q2까지 OEM과 CK 중 결정"],
    ["투자 회수", "로드숍 3개 + 2호점 고정비와 매장 조리 인건비가 겹침", "투자 상한 [ ]억, 손실 상한, 철수 기준 사전 승인"],
    ["본사 조직", "가맹 영업, 슈퍼바이저, 점주 지원 조직 신규 구축 필요", "2028년부터 구축 예산"],
  ], L, 1.8, CW, [1.3, 4.83, 3.6], { fontSize: 10, rowH: 0.36 });
  headerBox(s, L, 5.0, 1.6, 1.32, "막히면\n이렇게\n바꿉니다", RED, 12);
  textBox(s, L + 1.6, 5.0, CW - 1.6, 1.32, [
    { t: "외부 쌀국수 후보, 웍 인력 중 하나라도 막히면 → B안 (파일럿 주방에 장시간 육수 조건 반영)", b: true },
    { t: "OEM이 최소 발주량, 배합 보호에서 막히면 → 2호점은 매장 조리, 컨세션 메뉴를 좁히고 CK 검토를 앞당김", b: true },
    { t: "외부 후보가 없으면 → 1년 차 '컨세션 맛집' 카드가 약하다는 점을 그대로 보고", b: true },
  ], { border: RED, fontSize: 10.5, valign: "middle", after: 4 });
  banner(s, "투자 상한과 철수 기준은 첫 점포 계약 전에 정합니다");
}

// ---------- 14. 의사결정 요청 ----------
{
  const s = newSlide("8. 의사결정 요청", "원문: 05 5장 Q1~Q5.");
  headline(s, "결정을 요청드릴 사항은 다섯 가지입니다. 1기 조합은 지금 확정하지 않고, 90일 뒤 조합을 정하는 선택 규칙을 승인받고자 합니다.");
  table(s, [
    ["안건", "권고안", "트레이드오프", "시점"],
    ["1기 조합", { t: "선택 규칙 승인: 두 가지 확인을 통과하면 A안, 하나라도 막히면 B안", c: RED }, "90일간 중식과 쌀국수를 함께 준비하는 비용 [ ]", "2027.02"],
    ["오픈 방식", "3개 순차 (분기당 1개)", "몰입과 학습을 얻는 대신 마지막 브랜드 판정이 늦어짐", "지금"],
    ["게이트", "브랜드별 오픈 후 12개월 G1 + 2호점 관찰 뒤 G2. 모델숍 직영 유지, 가맹 지원 체계 선가동", "공정하지만 가맹과 컨세션이 2029년으로 감", "지금"],
    ["공급 체계", "OEM 위탁 (분할 배합)", "투자는 작지만 점포가 적을 때 최소 발주량과 레시피 유출이 걸림", "2028 Q2"],
    ["컨세션 첫 유닛, 외부 트랙", "첫 유닛 장소는 G2 뒤 결정. 외부 맛집은 확보된 후보 [ ]곳, 자체와 겹치지 않는 카테고리만", "1년 차 공백에 답하면서 자체 브랜드 자리를 지킴", "지금"],
  ], L, 1.8, CW, [1.55, 3.85, 3.28, 1.05], { fontSize: 11, rowH: [0.4, 0.86, 0.66, 0.86, 0.76, 0.92] });
  banner(s, "오늘 승인받을 것: 선택 규칙, 순차 오픈, 게이트 규칙, 외부 트랙 범위");
}

// ---------- 15. 90일 실행 과제 ----------
{
  const s = newSlide("9. 90일 실행 과제", "원문: 05 6장, 8장 1~3번. 2027년 2월 경영진 보고에서 1기 조합 A/B를 결정한다.");
  headline(s, "90일 안에 세 가지를 확인하면 1기 조합과 표준화 경로가 정해집니다. 외부 쌀국수 후보, 웍 인력, OEM 조건입니다.");
  const top = [
    ["외부 쌀국수 후보", "실재 여부와 입점 의향, 레시피 이전과 QSC 조건", "컨세션사업본부, 퓨처랩"],
    ["웍 숙련 인력", "확보 가능 일정, 인덕션 웍이 가스 웍을 대신할 수 있는지", "인사, 시설"],
    ["OEM 조건", "김치 베이스, 양념, 냉동 도우, 중식 소스, 육수의 최소 발주량, 단가, 분할 배합", "구매 담당"],
  ];
  const tw = 3.11, tg = 0.2;
  top.forEach((t, i) => {
    const x = L + i * (tw + tg);
    headerBox(s, x, 1.8, tw, 0.38, `확인 ${i + 1}. ${t[0]}`, RED, 12);
    textBox(s, x, 2.18, tw, 0.92, [{ t: t[1], s: 11, after: 3 }, { t: `담당: ${t[2]}`, c: BLUE, s: 10.5 }], { border: RED, valign: "middle" });
  });
  const cols = [
    ["30일", ["G1, G2 지표와 측정 인프라 점검", "투자 상한, 철수 기준 초안", "피자 근거 보강 (현장, 리뷰)", "외부 후보 풀 조사 착수", "OEM 시장 조사 착수"]],
    ["60일", ["김치 브랜드 시그니처 개발 (매장 조리)", "외부 후보 입점 의향 확인", "웍 인력 확인, 인덕션 웍 테스트", "쌀국수 매장 육수 테스트", "파일럿 상권, 컨세션 주방 조건표", "1개 팀 조직안"]],
    ["90일", ["경영진 보고: 1기 조합 결정", "김치 브랜드 점포 계약, 설계, SOP", "피자 도우, 전기 오븐 테스트", "OEM 후보 압축 (결정은 2028)", "로드숍 실적 패키지 양식", "자문밖 개선안"]],
  ];
  cols.forEach((c, i) => {
    const x = L + i * (tw + tg);
    chevron(s, x, 3.3, tw, 0.42, c[0], 12.5);
    textBox(s, x, 3.8, tw, 2.55, c[1].map(t => ({ t, b: true, s: 11.5, after: 8 })), { border: BLACK, valign: "top" });
  });
  banner(s, "확인 결과가 나오는 2027년 2월에 1기 조합을 다시 보고드립니다");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
