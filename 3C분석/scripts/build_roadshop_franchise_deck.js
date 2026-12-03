// 아모제 퓨처랩 신규 외식 브랜드 로드숍·가맹사업 전개 전략안 생성 스크립트
// 원문: 3C분석/20261202/05_3C시사점.md, 07 초안 문안진단, 사용자 양식 "F&B 프랜차이즈 사업전개 전략안"
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_roadshop_franchise_deck.js <출력경로> [apply_theme.js 경로]
// 양식: 좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목, 남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호.
// 서체는 맑은 고딕, 굵게. 검증하지 못한 숫자는 [ ]로 남긴다.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "아모제_로드숍_가맹사업전개_전략안.pptx";
const THEME_JS = process.argv[3];

const F = "맑은 고딕";
const NAVY = "1F3864";
const BANNER = "002060";
const BLUE = "0B5CAB";
const RED = "C00000";
const GRAY = "F2F2F2";
const LIGHT = "DEEAF6";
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
pres.title = "신규 외식 브랜드 로드숍·가맹사업 전개 전략안";
pres.author = "아모제 퓨처랩";

const SN = { x: 5.12, y: 7.12, w: 0.6, h: 0.25, fontFace: F, fontSize: 9, bold: true, color: BLACK, align: "center" };

pres.defineSlideMaster({ title: "COVER", background: { color: WHITE }, objects: [] });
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
const L = 0.55, CW = 9.73;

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

function source(s, text) {
  s.addText(text, { x: L, y: 6.2, w: CW, h: 0.26, fontFace: F, fontSize: 10, bold: true, color: MID, align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "source" });
}

function arrowRight(s, x, y, w = 0.32, h = 0.4, color = RED) {
  s.addShape(pres.shapes.RIGHT_ARROW, { x, y, w, h, fill: { color }, line: { color } });
}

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
  s.addText("신규 외식 브랜드 사업전개 전략안", { x: 0.8, y: 2.35, w: 9.25, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 3.32, w: 9.25, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("줄 서는 직영 로드숍으로 시작해 가맹과 컨세션으로 넓히는 3년 계획", { x: 0.8, y: 3.5, w: 9.25, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("로드숍 사업전개 / 가맹본부 구축 / 유닛 표준화", { x: 0.8, y: 4.0, w: 9.25, h: 0.4, fontFace: F, fontSize: 14, bold: true, color: MID, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("2026. 12  아모제 퓨처랩", { x: 0.8, y: 4.6, w: 9.25, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addNotes("보고 대상: 회장. 경영기획실(신규사업), 컨세션사업본부 동석 가정. 근거 원문은 3C분석/20261202/05_3C시사점.md. 검증하지 못한 숫자는 [ ]로 남겼다.");
}

// ---------- 2. 보고 요지 ----------
{
  const s = newSlide("1. 보고 요지", "원문: 05 한 줄 결론, 요약 2, 3-1. G1은 오픈 후 12개월 맛집화 게이트, G2는 2호 직영점 관찰과 원 운영팀 이탈 테스트로 보는 운영 이전 게이트. 번호 ①~④는 2026-12-02 확정 사업 방향의 번호. 시간 순서는 ④ 컨세션 첫 유닛이 ③ 가맹보다 먼저다.");
  headline(s, "아모제는 우량 컨세션 사업장과 대형 매장 운영 조직을 갖고 있지만, 이름으로 찾아오는 자체 브랜드는 아직 없습니다. 퓨처랩이 직영 로드숍에서 줄 서는 브랜드를 만들고, 검증한 브랜드만 가맹과 컨세션으로 넓힙니다.");
  subhead(s, "보고 요지");
  const cw = 3.11, gap = 0.2, y = 2.18;
  const items = [
    ["왜 로드숍인가", "줄은 로드숍에서 생기고,\n가맹은 직영 1년 실적이 있어야 열림", "회장 지시(줄 서는 맛집)와\n가맹 사업의 공통 출발점"],
    ["무엇을 여나", "김치 브랜드 + 디트로이트 피자\n+ 중식 또는 쌀국수", "2027년 분기마다 하나씩,\n세 번째는 90일 확인 뒤 결정"],
    ["어떻게 넓히나", "G1 맛집화 → G2 운영 이전\n→ 컨세션 입점, 가맹 개시", "참고 매장이 흔들린\n운영 인계 단계를 게이트로 막음"],
  ];
  items.forEach((it, i) => {
    const x = L + i * (cw + gap);
    chevron(s, x, y, cw, 0.46, it[0]);
    textBox(s, x, y + 0.56, cw, 1.12, [{ t: it[1], c: RED, s: 12, after: 4 }, { t: it[2], s: 11 }], { border: BLACK, align: "center", valign: "middle" });
  });
  table(s, [
    ["단계", "시기", "하는 일", "다음 단계로 넘어가는 기준"],
    ["① 기획, 파일럿 로드숍", "2027", "3개 브랜드 순차 오픈, 매장 조리로 맛 확정", { t: "G1: 오픈 후 12개월 맛집화", c: RED }],
    ["② 모델숍, 유닛 표준화", "2028", "레시피 정량화, OEM과 CK 결정, 2호 직영점", { t: "G2: 사람이 바뀌어도 같은 맛", c: RED }],
    ["④ 컨세션 입점", "2029 상반기", "기존 사업장에 첫 유닛, 퓨처랩과 공동 운영", "컨세션 인력만으로 QSC 유지"],
    ["③ 로드숍 확장, 가맹", "2029 하반기", "가맹본부 시스템 가동 뒤 모집, 직영 추가", "가맹점주 손익, 필수품목 공급"],
  ], L, 4.08, CW, [2.05, 1.2, 3.68, 2.8], { fontSize: 11, rowH: 0.42 });
  banner(s, "오늘 순차 런칭과 게이트 규칙, 점포별 투자 상한, 퓨처랩 1차 인원 승인을 요청드립니다");
}

// ---------- 3. 왜 지금 자체 브랜드인가 ----------
{
  const s = newSlide("2. 사업 배경", "근거: 2023년 인천공항 식음복합 사업권 우선협상대상자(파리크라상, 롯데GRS, 아워홈) [검색요약, 뉴데일리 2024-04]. SPC 2018년 T2 개장 때 26개 매장 중 자사 브랜드 18개 [검색요약, 시장경제]. CJ프레시웨이 고메브릿지 자체 코너 6개 [원문확인 CJ뉴스룸, 05 경 1-1]. 롯데GRS 플레이팅(전국 맛집, 한식 브랜드), 아워홈 T2 한식소담길(전국 한식 전문점) [검색요약, CEO스코어데일리 2026-02]. 2015년 3기 사업자로 아모제푸드 선정 [검색요약, 주간경향]. 2023년 입찰에 아모제가 참여했는지는 확인하지 못함. 회장 메시지는 사용자 전달(2026-12-01).");
  headline(s, "경쟁 컨세션사는 자사 가맹 브랜드 묶음과 전국 맛집 큐레이션을 들고 공항 식음 사업권에 들어옵니다. 아모제는 우량 사업장을 운영해 왔지만, 입찰과 MD 개편에서 내밀 자체 브랜드 실적이 비어 있습니다.");
  subhead(s, "경쟁 컨세션사가 입찰에서 쓰는 카드");
  table(s, [
    ["회사", "자체 브랜드 카드", "외부 맛집 카드", "인천공항 근거"],
    ["SPC", "파리바게뜨, 배스킨라빈스, 던킨, 파스쿠찌", "쉐이크쉑 등 해외 브랜드 라이선스", "2018 T2 개장 26개 매장 중 자사 브랜드 18개"],
    ["CJ 계열", "뚜레쥬르, 고메브릿지 자체 코너 6개", "-", "고메브릿지 메뉴, 2025 인천공항 맛있는 메뉴 대상"],
    ["롯데GRS", "롯데리아 등 자사 브랜드", "푸드코트 '플레이팅'에 전국 맛집 모음", "2023 식음복합 사업권 우선협상"],
    ["아워홈", "자사 한식 브랜드", "T2 '한식소담길'에 전국 한식 전문점 모음", "2023 식음복합 사업권 우선협상"],
  ], L, 2.15, CW, [1.35, 2.95, 2.95, 2.48], { fontSize: 10.5, rowH: 0.42 });
  const by = 4.45, bw = 4.78;
  headerBox(s, L, by, bw, 0.38, "아모제가 가진 것", BLUE, 12);
  textBox(s, L, by + 0.38, bw, 1.32, [
    { t: "인천공항 T1, T2를 비롯한 컨세션 사업장 운영 이력", b: true },
    { t: "야구장, 레저시설, 호텔, 백화점까지 이어진 사업장", b: true },
    { t: "대형 매장 운영 인력, 구매 조직, 공사 승인 경험", b: true },
  ], { border: BLACK, fontSize: 11, valign: "middle", after: 4 });
  headerBox(s, L + bw + 0.17, by, bw, 0.38, "비어 있는 것", RED, 12);
  textBox(s, L + bw + 0.17, by + 0.38, bw, 1.32, [
    { t: "이름으로 찾아오는 자체 브랜드", b: true, c: RED },
    { t: "외부 맛집은 계약이 끝나면 떠나고, 브랜드 자산이 아모제에 쌓이지 않음", b: true },
    { t: "우량 점포는 많지만 임팩트 있는 브랜드가 필요하다는 회장 메시지", b: true },
  ], { border: BLACK, fontSize: 11, valign: "middle", after: 4 });
  source(s, "출처: 시장경제, 뉴데일리, CEO스코어데일리, CJ뉴스룸 보도 종합 [검색요약]");
  banner(s, "다음 입찰과 사업장 MD 개편에 들고 갈 자체 브랜드 실적부터 만듭니다");
}

// ---------- 4. 왜 로드숍 직영부터인가 ----------
{
  const s = newSlide("2. 사업 배경", "근거: 사용자 양식 'F&B 프랜차이즈 사업전개 전략안' 5~6쪽(Pilot Shop → Model Shop → 프랜차이즈 체인). 가맹사업법 직영점 운영 요건(직영점 1개 이상, 1년 이상 운영해야 정보공개서 신규 등록) [검색요약, 법률신문, 서울시]. 시행일과 예외 조항은 법무 확인 필요. 줄과 리뷰가 로드숍에서 생긴다는 판단은 05 고 4-2, 시1의 [추론].");
  headline(s, "가맹은 직영점을 1년 이상 운영해야 열 수 있고, 줄과 리뷰는 손님이 일부러 찾아오는 로드숍에서 쌓입니다. 파일럿 로드숍 하나가 회장 지시와 가맹 사업을 함께 여는 출발점입니다.");
  subhead(s, "파일럿샵에서 모델샵, 가맹과 컨세션으로");
  const y = 2.3, w = 2.85, h = 2.6, g = 0.59;
  const st = [
    ["Pilot Shop", "직영 로드숍", NAVY, ["매장 조리로 맛을 확정", "시그니처 메뉴 하나로 줄을 세움", "12개월 운영으로 맛집화 판정(G1)"]],
    ["Model Shop", "가맹 표준 모델", RED, ["레시피 정량화, 사전 조리 방식 결정", "2호 직영점에서 같은 맛 재현", "투자, 손익 시뮬레이션 확정(G2)"]],
    ["확장", "가맹 + 컨세션", BLUE, ["바깥쪽: 로드숍 직영 추가, 가맹", "안쪽: 자사 컨세션 사업장 입점", "입찰 제안서에 로드숍 실적 반영"]],
  ];
  st.forEach((v, i) => {
    const x = L + i * (w + g);
    headerBox(s, x, y, w, 0.75, `${v[0]}\n(${v[1]})`, v[2], 15);
    textBox(s, x, y + 0.75, w, h - 0.75, v[3].map(t => ({ t, b: true, s: 11.5, after: 8 })), { border: v[2], borderW: 1.5, valign: "middle" });
    if (i < 2) arrowRight(s, x + w + 0.12, y + h / 2 - 0.2, 0.35, 0.4);
  });
  textBox(s, L, 5.05, CW, 1.05, [
    { t: "법 요건: 가맹점 모집 전 직영점 1개 이상, 1년 이상 운영 실적 필요 (정보공개서 신규 등록 조건, 시행일과 예외는 법무 확인)", c: RED, s: 11.5, after: 6 },
    { t: "그래서 파일럿 1년은 맛집화 검증 기간이면서, 가맹 개시 요건을 채우는 기간입니다", s: 11.5 },
  ], { border: BLACK, valign: "middle", fill: GRAY });
  source(s, "출처: 가맹사업법 직영점 운영 요건 [검색요약] 법률신문, 서울시 경제 누리집. 시행일과 예외 조항은 법무 확인");
  banner(s, "로드숍 1년 실적이 가맹 요건과 컨세션 입점 근거를 함께 채웁니다");
}

// ---------- 5. 참고 사례: 본우리반상 ----------
{
  const s = newSlide("2. 사업 배경", "근거: 본우리반상 2016년 직영 출발, 6년 검증 뒤 2022년 가맹, 2026년 8월 31개점 중 25개(약 81%) 특수상권, 로드상권 6개 [검색요약, 아이뉴스24 인터뷰]. 병원 상권 10호점(연세암병원점, 2026-02), 고대안암병원점은 본아이에프 단일 가맹점 첫 월 매출 2억 원 [검색요약, 스마트투데이]. 2026-12-02 사용자 표현은 '본아이에프와 반대 방향'. 05 3-6은 차이를 '검증 뒤 판로'로 좁혀 썼다. 이 장은 그 보정을 따른다.");
  headline(s, "본우리반상은 직영 6년 검증 뒤 가맹을 열었고, 지금 매장의 약 81%가 특수상권입니다. 아모제는 같은 검증 순서를 밟고, 특수상권은 자사 사업장으로 직접 엽니다.");
  subhead(s, "참고 사례: 본우리반상의 성장 경로");
  const y = 2.2, w = 2.24, g = 0.26;
  const tl = [
    ["2016", "직영점 출발"],
    ["2016~2021", "6년간 고객 반응, 운영 안정성, 사업성 검증"],
    ["2022", "가맹사업 시작"],
    ["2026. 8", "31개점 중 25개 특수상권 (약 81%)"],
  ];
  tl.forEach((t, i) => {
    const x = L + i * (w + g);
    chevron(s, x, y, w, 0.45, t[0], 13);
    textBox(s, x, y + 0.52, w - 0.1, 0.75, [{ t: t[1], s: 11 }], { valign: "middle", align: "center" });
  });
  table(s, [
    ["항목", "본우리반상 (본아이에프)", "아모제 신규 브랜드"],
    ["검증", "직영 6년 뒤 가맹", { t: "파일럿 로드숍 12개월(G1) + 2호 직영점 관찰(G2)", c: RED }],
    ["특수상권 운영 주체", "가맹점주 (병원, 오피스, KTX역)", { t: "아모제 직접 운영 (공항, 야구장, 레저, 호텔)", c: RED }],
    ["로드숍 운영 주체", "가맹점주", "직영 추가 출점 + 가맹점주"],
    ["확인된 성과", "고대안암병원점, 가맹점 첫 월 매출 2억 원", "[ ] (G1 판정 뒤 채움)"],
  ], L, 3.6, CW, [2.1, 3.5, 4.13], { fontSize: 11, rowH: 0.48 });
  source(s, "출처: 아이뉴스24 본우리반상 인터뷰(2026), 스마트투데이 병원상권 기사(2025.12, 2026.2) [검색요약]");
  banner(s, "특수상권 판로를 이미 가졌으니, 가맹은 지원 체계를 갖춘 뒤에 엽니다");
}

// ---------- 6. 3C 진단 ----------
{
  const s = newSlide("3. 3C 진단", "원문: 05 1장 3C 교차 분석표, 시1~시5. 고객 인용 두 개는 참고 매장 리뷰 원문 [원문확인, 폴레 수집, 03 고객분석 3-2·4-1]. '본점에 비해 연한 느낌'은 국밥 참고 매장 한 곳의 분점 리뷰 [검색요약]. 공항 여객과 방한 외래객은 05 고 1-1 [원문확인]. 판정을 센 숫자는 쓰지 않았다(07 문안진단 2-1).");
  headline(s, "아모제는 검증한 브랜드를 받아 줄 사업장과 구매 조직을 갖고 있습니다. 빈 카테고리는 거의 없어, 익숙한 메뉴 안에서 이름으로 불리는 시그니처 하나로 줄을 세워야 합니다.");
  const w = 3.11, gap = 0.2, y = 1.8;
  const cols = [
    ["자사 (Company)", ["컨세션 사업장, 대형 매장 운영 인력, 구매 조직", "퓨처랩 내부 노하우로 바로 기획할 후보 5개"], ["이름으로 찾아오는 자체 브랜드가 없음", "CK 없음, 가맹 조직과 로드숍 집객은 새로 구축"]],
    ["경쟁 (Competitor)", ["김치 찌개+구이 더블 시그니처, 디트로이트 피자 전문점은 선례 소수", "공항 여객, 방한 외래객 증가로 컨세션 수요 성장"], ["아워홈, 본아이에프도 브랜드 묶음으로 같은 칸 진입", "공항은 비교 대상 매장이 이미 있는 채널"]],
    ["고객 (Customer)", ["참고 매장 칭찬은 메뉴 하나를 짚음. \"점심에 오직 김치찌개만을 먹으러 가도 인정\" [리뷰, 은주정]", "\"그동안 먹었던 쌀국수와 다른 새로운 맛\" [리뷰, 을지깐깐]"], ["방송, 화제로 생긴 줄은 1년 안에 빠짐", "분점에서 \"국물은 본점에 비해 연한 느낌\" [리뷰, 국밥 참고 매장]"]],
  ];
  cols.forEach((c, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, y, w, 0.42, c[0], NAVY, 13);
    textBox(s, x, y + 0.42, w, 3.3, [
      { t: "강점", c: BLUE, s: 12, after: 2 },
      ...c[1].map(t => ({ t, b: true, s: 11.5, after: 6 })),
      { t: "과제", c: RED, s: 12, after: 2 },
      ...c[2].map(t => ({ t, b: true, s: 11.5, after: 6 })),
    ], { border: BLACK, margin: [6, 7, 6, 7] });
  });
  textBox(s, L, 5.65, CW, 0.7, [
    { t: "경쟁이 비어 있다고 본 칸은 김치구이 저녁 하나. 나머지는 같은 카테고리 안에서 시그니처로 차별화해야 함 [판단]", c: RED, s: 11.5 },
  ], { border: RED, valign: "middle", align: "center" });
  banner(s, "1기는 근거가 가장 두꺼운 김치 브랜드부터 열어 첫 로드숍 실적을 앞당깁니다");
}

// ---------- 7. 1기 브랜드 조합 ----------
{
  const s = newSlide("4. 1기 브랜드", "원문: 05 요약 1, 3-4-1, 3-4-2, 3-4-5. 판단 근거는 세 분석 종합 [추론]. 후보 참고 모델 법무는 문제없음 [사용자확인]. 컨셉 문구 가안은 이 장에 넣지 않았다(실제 고객 발화로 읽히는 문제, 07 문안진단 1-1). 순서: 김치 브랜드 → 기타 칸 → 피자.");
  headline(s, "퓨처랩 내부 노하우로 바로 기획할 수 있는 후보 가운데 김치 브랜드와 디트로이트 피자를 고정합니다. 세 번째 칸은 90일 안에 외부 쌀국수 후보와 웍 인력을 확인해 중식과 쌀국수 중에서 정합니다.");
  subhead(s, "1기 3개 브랜드와 선택 규칙");
  table(s, [
    ["칸", "브랜드 후보", "시그니처 (1인 메뉴)", "판단 근거", "오픈"],
    ["한식", "돼지김치찌개, 김치구이 전문점", "숙성 김치 돼지김치찌개", "점심 김치찌개 단일 맛집 수요, 김치구이 저녁은 경쟁이 빈 칸", { t: "2027 Q2", c: RED }],
    ["기타 A", "중식 캐주얼", "짜장, 짬뽕 중 한 그릇", "내부 기획, 메뉴 개발 노하우. 웍 숙련 인력이 조건", { t: "2027 Q3", c: RED }],
    ["기타 B", "쌀국수 캐주얼", "다른 국물 쌀국수 1인", "국물 차별 리뷰 근거 두꺼움. 매장 장시간 육수가 조건", { t: "2027 Q3", c: RED }],
    ["양식", "디트로이트 피자 & 파스타", "1인 팬 피자", "선례 소수, 국내 수요 근거는 90일 안에 보강", { t: "2027 Q4", c: RED }],
  ], L, 2.15, CW, [0.9, 2.3, 2.0, 3.53, 1.0], { fontSize: 10.5, rowH: 0.48 });
  const y = 4.75, w = 4.78;
  headerBox(s, L, y, w, 0.38, "확인 1. 외부 쌀국수 후보 실재, 입점 의향", BLUE, 11.5);
  headerBox(s, L + w + 0.17, y, w, 0.38, "확인 2. 웍 숙련 인력 [ ]명 확보 일정", BLUE, 11.5);
  textBox(s, L, y + 0.48, CW, 1.15, [
    { t: "둘 다 통과 → A안: 김치 + 피자 + 중식 (쌀국수는 외부 맛집으로 컨세션에 유치)", c: RED, s: 11.5, after: 6 },
    { t: "하나라도 막힘 → B안: 김치 + 피자 + 쌀국수 (근거 두께와 고객 잠식 기준으로는 B가 앞섬)", s: 11.5, after: 6 },
    { t: "피자 근거 보강이 막히면 양식 칸만 오므라이스 + 수제 돈카츠로 교체", c: MID, s: 10.5 },
  ], { border: BLACK, valign: "middle" });
  banner(s, "지금 승인받을 것은 조합이 아니라 90일 뒤 조합을 정하는 선택 규칙입니다");
}

// ---------- 8. 사업전개 4단계와 게이트 ----------
{
  const s = newSlide("5. 사업전개 단계", "원문: 05 3-1, 3-3, 시2. 참고 매장 사실은 사용자 확인: 삼산회관 본점, 피자덕후 본점은 권리금이 높아 직영점을 매각한 뒤 인수 운영자의 운영과 마케팅 역량 부족으로 쇠퇴. 미몽 양재점은 매출은 좋았으나 가맹사업 부진으로 권리를 매각.");
  headline(s, "참고 매장들은 줄을 세운 뒤 매각, 인계, 가맹 단계에서 흔들렸습니다. 맛집화(G1)와 운영 이전(G2) 두 게이트를 통과한 브랜드만 가맹과 컨세션으로 넘깁니다.");
  subhead(s, "사업 전개 4단계와 두 개의 게이트");
  const w = 2.37, gap = 0.08, y = 2.18;
  const st = [
    ["① 파일럿 로드숍", "2027 / 퓨처랩", "매장 조리로 맛 확정, 시그니처 중심 운영", "CK가 없어 주방 면적과 프렙 인력 부담"],
    ["② 모델숍, 표준화", "2028 / 퓨처랩, 구매", "레시피 정량화, 2호 직영점, OEM과 CK 결정", "표준화로 맛이 약해질 위험"],
    ["④ 컨세션 입점", "2029 상반기 / 컨세션", "기존 사업장 안 첫 유닛, 공동 운영", "OEM 반제품과 주방 조건"],
    ["③ 로드숍 확장, 가맹", "2029 하반기 / 퓨처랩", "직영 추가, 가맹 1호점", "가맹 영업, SV, 점주 지원 조직 신규 구축"],
  ];
  st.forEach((v, i) => {
    const x = L + i * (w + gap);
    chevron(s, x, y, w, 0.46, v[0], 12.5);
    textBox(s, x, y + 0.56, w, 2.2, [
      { t: v[1], s: 11, after: 8 },
      { t: "하는 일", c: BLUE, s: 11.5 },
      { t: v[2], s: 11, after: 8 },
      { t: "과제", c: RED, s: 11.5 },
      { t: v[3], s: 11 },
    ], { border: BLACK, margin: [6, 7, 6, 7] });
  });
  const gy = 5.1, gw = 4.78;
  headerBox(s, L, gy, 0.8, 1.2, "G1", RED, 16);
  textBox(s, L + 0.8, gy, gw - 0.8, 1.2, [{ t: "맛집화 게이트 (①→②)", c: RED, s: 11.5, after: 3 }, { t: "오픈 후 12개월. 평점, 재방문, 시그니처 비중, 노출 효과를 뺀 웨이팅, 매장 수익성", s: 10.5 }], { border: RED, valign: "middle" });
  headerBox(s, L + gw + 0.17, gy, 0.8, 1.2, "G2", RED, 16);
  textBox(s, L + gw + 0.97, gy, gw - 0.8, 1.2, [{ t: "운영 이전 게이트 (②→③④)", c: RED, s: 11.5, after: 3 }, { t: "2호 직영점 관찰, 원 운영팀 없이 운영, 반제품 블라인드 테스트 통과", s: 10.5 }], { border: RED, valign: "middle" });
  banner(s, "모델숍은 권리금 차익이 생겨도 팔지 않고, 운영 인계는 시험한 뒤에 합니다");
}

// ---------- 9. 파일럿 1호점 설계 기준 ----------
{
  const s = newSlide("6. 파일럿 1호점", "근거: 사용자 양식 17쪽(표준 투자비 구성). 1호점 투자비와 손익이 정보공개서 숫자가 된다는 점은 가맹사업법 정보공개서 기재 구조에 따른 판단 [추론]. CK 없음 [사용자확인]. 금액, 평수, 인원은 상무, 재경팀과 확정할 값이라 [ ]로 둔다.");
  headline(s, "1호점은 가맹점 표준 모델 크기로 엽니다. 1호점의 투자비와 손익이 가맹 손익 시뮬레이션의 기준이 됩니다. 본사 지원 없이 점주가 돌릴 수 있는 매장이어야 합니다.");
  subhead(s, "1호점 표준 투자비와 운영 기준");
  table(s, [
    ["구분", "항목", "금액"],
    ["점포비", "보증금, 권리금, 임차료, 각종 인허가", "[ ]"],
    ["공사", "인테리어, 익스테리어, 간판, 추가 공사", "[ ]"],
    ["설비", "주방 설비 (김치 숙성 냉장, 직화 덕트 등), 전용 시설", "[ ]"],
    ["초도", "초도 기물, 초도 식자재, 유니폼, 홍보물", "[ ]"],
    ["브랜딩", "BI, 메뉴 사진, 오픈 콘텐츠", "[ ]"],
    ["운영 버퍼", "오픈 뒤 [ ]개월 운영 손실 대비", "[ ]"],
    [{ t: "합계", c: RED }, { t: "점포별 투자 상한 (사전 승인)", c: RED }, { t: "[ ]억 원", c: RED }],
  ], L, 2.15, 5.6, [1.15, 3.35, 1.1], { fontSize: 10.5, rowH: 0.47 });
  const x2 = L + 5.8, w2 = CW - 5.8;
  headerBox(s, x2, 2.15, w2, 0.38, "1호점 운영 기준", NAVY, 12);
  textBox(s, x2, 2.53, w2, 3.3, [
    { t: "크기: 가맹 표준 [ ]평", b: true, s: 11, after: 6 },
    { t: "인원: 가맹점 표준 [ ]명 + 본사 파견 1명 (SOP 작성)", b: true, s: 11, after: 6 },
    { t: "주방: 1년 차는 매장 조리. 숙성 냉장, 직화 덕트, 프렙 공간 확보", b: true, s: 11, after: 6 },
    { t: "상권: 오피스 점심 + 외지인 저녁이 겹치는 곳", b: true, s: 11, after: 6 },
    { t: "목표: 점주 기준 투자 회수 [ ]개월, 영업이익률 [ ]%", b: true, s: 11, c: RED, after: 6 },
    { t: "철수 기준: 누적 손실 [ ] 초과 시 전환 또는 중단", b: true, s: 11 },
  ], { border: BLACK, margin: [8, 8, 8, 8] });
  banner(s, "회수 기간 목표를 먼저 정하고, 거기서 점포별 투자 상한을 거꾸로 계산합니다");
}

// ---------- 10. 맛집화 판정 (G1) ----------
{
  const s = newSlide("6. 파일럿 1호점", "원문: 05 3-2. 목표값은 모두 [ ]. 선택 지표 8개(리뷰 증가, 시그니처 언급률, 부정 키워드, 자발 공유, 목적형 방문, 대기 이탈률, 1인 주문 비중과 제공 시간, 외국인 결제 비중) 중 [ ]개 이상. 방송, 화제로 생긴 줄은 1년 안에 빠진다 [고 4-3].");
  headline(s, "맛집 여부는 다섯 개 필수 지표로 판정합니다. 3개월 점검을 통과하기 전에는 유입을 키우지 않고, 9개월부터 컨세션사업본부가 함께 유닛을 설계합니다.");
  subhead(s, "G1 판정 지표와 분기 점검", L, 1.74, 5.2);
  table(s, [
    ["필수 지표", "측정", "목표"],
    ["평점", "네이버, 카카오, 구글", "[ ] 이상"],
    ["재방문율", "30일, 90일", "[ ]%, [ ]%"],
    ["시그니처 주문 비중", "POS 메뉴 믹스", "[ ]% 이상"],
    ["웨이팅", "노출 효과 뺀 점심, 저녁 대기 팀", "[ ]팀, [ ]주 연속"],
    ["매장 수익성", "오픈 비용 뺀 월 손익", "영업이익률 [ ]%"],
  ], L, 2.15, 5.2, [1.6, 2.2, 1.4], { fontSize: 10.5, rowH: 0.46 });
  textBox(s, L, 5.0, 5.2, 1.3, [
    { t: "판정: 필수 전부 + 선택 [ ]개 → 통과", c: RED, s: 11, after: 4 },
    { t: "필수 1개 미달 → [ ]개월 1회 연장", s: 10.5, after: 4 },
    { t: "필수 2개 이상 미달 → 전환, 중단 검토", s: 10.5 },
  ], { border: RED, valign: "middle" });
  const x2 = L + 5.4, w2 = CW - 5.4;
  const q = [
    ["3개월", "기준선 점검. 평점, 시그니처 비중 통과 뒤 시그니처 중심 바이럴 시작"],
    ["6개월", "재방문, 웨이팅 유지 확인. 시그니처, 가격 수정은 1회"],
    ["9개월", "컨세션사업본부 합류. 1인 메뉴, 제공 시간, OEM 시제품 블라인드"],
    ["12개월", "G1 판정. 통과하면 ② 모델숍 재편으로"],
  ];
  q.forEach((v, i) => {
    const yy = 1.8 + i * 1.12;
    headerBox(s, x2, yy, 1.05, 0.95, v[0], i === 3 ? RED : NAVY, 13);
    textBox(s, x2 + 1.05, yy, w2 - 1.05, 0.95, [{ t: v[1], s: 10.5 }], { border: BLACK, valign: "middle" });
  });
  banner(s, "방송, 화제로 생긴 줄은 빼고, 시그니처를 먹으러 오는 손님으로 판정합니다");
}

// ---------- 11. 가맹본부 시스템 구축 ----------
{
  const s = newSlide("7. 가맹본부 구축", "근거: 사용자 양식 18쪽(본부 시스템 구축 FLOW 5단계)을 05 로드맵 일정에 맞춰 배치. 가맹 지원 체계 선가동은 미몽 양재점 사례에서 나온 원칙 [사용자확인]. 필수품목 공급은 CK 없음 [사용자확인]이라 OEM 또는 CK 결정(2028 Q2) 위에서 설계.");
  headline(s, "가맹 개시(2029 하반기)에 맞춰 본부 시스템을 2027년부터 단계별로 만듭니다. 슈퍼바이저, 오픈 지원, 필수품목 공급 체계를 갖춘 뒤에 가맹점을 모집합니다.");
  subhead(s, "가맹본부 시스템 구축 FLOW");
  const w = 1.89, g = 0.07, y = 2.18;
  const st = [
    ["STEP 1", "모델 진단", "2027", ["직영 운영 장단점 진단", "개선 사항 도출", "G1 지표 측정 체계"]],
    ["STEP 2", "전략 수립", "2028 상반기", ["유닛 표준화, SI 재설계", "OEM과 CK 결정", "가맹 BIZ 모델, 출점 상권 기준"]],
    ["STEP 3", "조직 설계", "2028 하반기", ["SV, 가맹영업, 교육 인력 채용", "업무 분장, 성과 지표", "2호점 운영 인력 분리"]],
    ["STEP 4", "시스템 정비", "2029 상반기", ["정보공개서, 가맹계약서", "필수품목 공급 계약", "분쟁 방지 장치"]],
    ["STEP 5", "매뉴얼 정비", "2029 하반기", ["개점, 운영, 조리 매뉴얼", "점주 교육 커리큘럼", { t: "가맹 1호점 오픈", c: RED }]],
  ];
  st.forEach((v, i) => {
    const x = L + i * (w + g);
    headerBox(s, x, y, w, 0.75, `${v[0]}\n${v[1]}`, i === 4 ? RED : NAVY, 13);
    textBox(s, x, y + 0.75, w, 0.38, [{ t: v[2], c: BLUE, s: 11 }], { align: "center", valign: "middle", fill: LIGHT });
    textBox(s, x, y + 1.13, w, 1.75, v[3].map(t => (typeof t === "string" ? { t, b: true, s: 10.5, after: 6 } : { t: t.t, c: t.c, b: true, s: 10.5 })), { border: BLACK, valign: "top" });
  });
  headerBox(s, L, 5.25, 1.6, 1.05, "가맹 개시\n기준", RED, 13);
  textBox(s, L + 1.6, 5.25, CW - 1.6, 1.05, [
    { t: "G2 통과 / 직영 1년 운영 요건 충족 / SV 1인당 담당 매장 [ ]개 체계 가동", b: true, s: 11, after: 4 },
    { t: "필수품목 공급 계약 확정 / 가맹점주 표준 손익 영업이익률 [ ]% / 정보공개서 등록", b: true, s: 11 },
  ], { border: RED, valign: "middle" });
  banner(s, "2028년 가맹 조직 구축 예산을 2027년 말 G1 결과와 함께 상정합니다");
}

// ---------- 12. 퓨처랩 조직 ----------
{
  const s = newSlide("8. 퓨처랩 조직", "원문: 05 3-4-6, 3-4-7. 사용자 양식 19쪽(가맹본부 조직도)을 단계별로 나눔. 현재 조직도상 퓨처랩 1명(2026-12-01 조직도). 사내 협업: 경영기획실(재경, 인사, 구매혁신), 컨세션사업본부 퀄리티실. 구매 담당 보유 [사용자확인]. 인원은 [ ].");
  headline(s, "퓨처랩은 작게 시작해 매장 성과에 맞춰 늘립니다. 메뉴 책임자, 점장, SNS 계정은 브랜드마다 한 사람이 끝까지 맡고, 구매, 공사, 데이터는 세 브랜드가 함께 씁니다.");
  subhead(s, "단계별 조직 구성");
  table(s, [
    ["구분", "2027 파일럿", "2028 표준화", "2029 확장"],
    ["총괄", { t: "퓨처랩 사업부장", colspan: 3, align: "center" }],
    ["브랜드별 전담", "헤드셰프, 점장, 프렙 (브랜드당 [ ]명)", "2호점 점장, 조리 리드 (본점과 분리)", "컨세션 공동 운영 파견 [ ]명"],
    ["공통 기능", "SOP와 QSC, 점포 개발, 마케팅 각 1명", "OEM 품질 관리, 데이터 대시보드", "교육 담당"],
    ["가맹 조직", "-", { t: "SV, 가맹영업 채용 시작", c: RED }, { t: "가맹영업, SV [ ]명, 오픈 지원", c: RED }],
    ["사내 협업", { t: "경영기획실(재경, 인사, 구매혁신) / 구매 담당(OEM) / 컨세션사업본부 퀄리티실(QSC)", colspan: 3 }],
  ], L, 2.15, CW, [1.5, 2.9, 2.65, 2.68], { fontSize: 10.5, rowH: [0.4, 0.4, 0.6, 0.6, 0.45, 0.45] });
  const y = 5.45, w = 4.78;
  headerBox(s, L, y, 1.3, 0.85, "나누는 것", BLUE, 12.5);
  textBox(s, L + 1.3, y, w - 1.3, 0.85, [{ t: "메뉴 책임자, 점장, 매장 경험, SNS 계정. G1까지 교체하지 않음", s: 10.5 }], { border: BLUE, valign: "middle" });
  headerBox(s, L + w + 0.17, y, 1.3, 0.85, "묶는 것", NAVY, 12.5);
  textBox(s, L + w + 1.47, y, w - 1.3, 0.85, [{ t: "구매와 OEM 협상, 시공 협력사, 채용 풀, 데이터. 품목을 묶어 최소 발주량 부담을 줄임", s: 10.5 }], { border: NAVY, valign: "middle" });
  banner(s, "1차 인원 [ ]명으로 시작하고, 2호점과 가맹 인력은 게이트 통과 때마다 요청합니다");
}

// ---------- 13. 3년 로드맵 ----------
{
  const s = newSlide("9. 3년 로드맵", "원문: 05 요약 2, 3-4-5. 달력 연도는 착수 2026-12 기준. 기타 칸은 중식(A) 또는 쌀국수(B). 신규 오픈은 파일럿, 2호점, 컨세션 첫 유닛을 합쳐 분기당 하나. 사용자 발언(2026-12-03)의 '첫 컨세션 유닛 4~5월 목표'는 연도, 사업장, 브랜드 주체를 확인하지 못해 이 표에 반영하지 않았다.");
  headline(s, "2027년에 세 브랜드를 분기마다 하나씩 열고, 2028년 맛집화 판정과 표준화를 거쳐, 2029년에 컨세션 첫 유닛과 가맹 1호점을 엽니다.");
  table(s, [
    ["구분", "착수 90일\n(~2027.02)", "2027", "2028 상반기", "2028 하반기", "2029 상반기", "2029 하반기"],
    ["퓨처랩\n로드숍", "1기 조합 결정, 김치 브랜드 시그니처 개발, 파일럿 상권", "Q2 김치 브랜드\nQ3 기타 칸\nQ4 피자\n(모두 매장 조리)", "김치 G1, 모델숍 재편, OEM과 CK 결정", "김치 2호 직영(Q3), 원 운영팀 이탈 테스트(Q4)", "김치 G2, 기타 칸 2호 직영 준비", { t: "가맹 1호점(김치부터), 직영 추가 출점", c: RED }],
    ["가맹본부", "투자 상한, 철수 기준", "모델 진단, 지표 측정", "유닛 표준화, 가맹 BIZ 모델", "SV, 가맹영업 채용", "정보공개서, 필수품목 공급 계약", "매뉴얼, 점주 교육"],
    ["컨세션\n사업본부", "사업장별 주방 조건표", "9개월 점검부터 합류, 유닛 조건 초안", "입찰 제안서에 로드숍 실적 반영", "첫 유닛 준비 (시설 승인, 반제품)", { t: "첫 컨세션 유닛(Q2), 공동 운영", c: RED }, "다른 사업장, 휴게소 직계약으로 확대"],
    ["판정", "경영진: 1기 조합", "브랜드별 3개월 점검", "김치 G1, 기타 칸 G1", "2호점 관찰, 피자 G1", "김치 G2", "점주 손익, 컨세션 손익"],
  ], L, 2.15, CW, [1.15, 1.43, 1.43, 1.43, 1.43, 1.43, 1.43], { fontSize: 10, rowH: [0.5, 1.05, 0.7, 0.9, 0.6] });
  textBox(s, L, 1.72, CW, 0.36, [{ t: "원칙: 신규 오픈은 분기당 하나 / 1년 차는 매장 조리 / 3개월 점검 통과 전 유입 확대 없음", c: RED, s: 11 }], { align: "center", valign: "middle" });
  banner(s, "착수 90일 결과로 2027년 2월에 1기 조합과 1호점 계약을 다시 보고드립니다");
}

// ---------- 14. 조직별로 얻는 것 ----------
{
  const s = newSlide("10. 협업 구조", "원문: 05 7장 내부 설득 포인트. 회장 메시지와 경영기획실, 컨세션사업본부 니즈는 사용자 전달(2026-12-01).");
  headline(s, "회장 지시, 경영기획실의 직영 후 가맹, 컨세션사업본부의 검증 후 입점은 같은 브랜드에서 만납니다. 두 게이트를 통과한 브랜드 하나가 세 조직의 성과가 됩니다.");
  subhead(s, "조직별 기대와 퓨처랩이 드릴 것");
  table(s, [
    ["조직", "원하는 것", "퓨처랩이 드릴 것", "요청할 것"],
    ["회장", "임팩트 있는 브랜드, 줄 서는 맛집을 사업장에", "1년 안에 로드숍 3개 순차 오픈, 오픈 후 12개월 판정", "순차 런칭과 게이트 규칙 승인"],
    ["경영기획실\n(신규사업)", "직영 후 가맹, 투자 통제", "직영 1년 요건을 채운 뒤 지원 체계를 갖춰 가맹 개시, 점포별 투자 상한과 철수 기준 사전 설정", "투자 상한, 2028년 가맹 조직 예산"],
    ["컨세션\n사업본부", "직영, 테스트, 표준화를 거친 브랜드의 특수매장 입점", "G2를 통과한 브랜드만 이관, 9개월 점검부터 유닛 공동 설계, 입찰 제안서용 로드숍 실적", "주방 조건표, 9개월 점검 참여, 첫 유닛 공동 운영"],
  ], L, 2.15, CW, [1.45, 2.4, 3.65, 2.23], { fontSize: 10.5, rowH: [0.42, 0.85, 1.0, 1.1] });
  const y = 5.65;
  headerBox(s, L, y, 2.0, 0.7, "공통 성과 지표", NAVY, 12.5);
  textBox(s, L + 2.0, y, CW - 2.0, 0.7, [{ t: "로드숍 실적 패키지: 웨이팅, 평점, 재방문, 시그니처 언급률. 입찰 제안서 대표 매장 칸에 그대로 사용", s: 11 }], { border: NAVY, valign: "middle" });
  banner(s, "컨세션 입점 매장의 매출은 컨세션사업본부 실적으로 잡습니다");
}

// ---------- 15. 승인 요청과 90일 과제 ----------
{
  const s = newSlide("11. 승인 요청", "원문: 05 5장 의사결정 사항, 6장 90일 실행 과제. 자문밖 개선안은 사용자 업무 범위 밖(2026-12-03)이라 90일 과제에서 뺐다.");
  headline(s, "오늘은 다섯 가지 원칙과 상한을 승인받고, 90일 안에 1기 조합과 1호점 계약을 확정해 다시 보고드립니다.");
  const lw = 4.6;
  headerBox(s, L, 1.8, lw, 0.42, "오늘 승인 요청", RED, 13);
  textBox(s, L, 2.22, lw, 4.1, [
    { t: "1. 3개 브랜드 순차 런칭과 G1, G2 게이트 규칙", s: 11.5, after: 10 },
    { t: "2. 1기 조합 선택 규칙 (90일 확인 뒤 A안 또는 B안)", s: 11.5, after: 10 },
    { t: "3. 점포별 투자 상한 [ ]억 원, 누적 손실 상한, 철수 기준", s: 11.5, after: 10, c: RED },
    { t: "4. 퓨처랩 1차 인원 [ ]명 (헤드셰프, 점장, SOP, 점포 개발, 마케팅)", s: 11.5, after: 10 },
    { t: "5. 모델숍 직영 유지, 가맹 지원 체계 선가동 원칙", s: 11.5 },
  ], { border: RED, borderW: 1.5, margin: [10, 10, 10, 10] });
  const x2 = L + lw + 0.2, w2 = CW - lw - 0.2;
  const cols = [
    ["30일", "G1, G2 지표 정의 / 투자 상한 초안 / 외부 쌀국수 후보 조사 / OEM 시장 조사 / 피자 근거 보강"],
    ["60일", "김치 브랜드 시그니처 개발 / 외부 후보 입점 의향 / 웍 인력 확인 / 파일럿 상권 후보 / 퓨처랩 조직안"],
    ["90일", "경영진 보고: 1기 조합 결정 / 김치 브랜드 점포 계약, 주방 설계, SOP v1 / OEM 후보 압축"],
  ];
  cols.forEach((c, i) => {
    const yy = 1.8 + i * 1.5;
    chevron(s, x2, yy, w2, 0.42, c[0], 12.5);
    textBox(s, x2, yy + 0.47, w2, 0.95, [{ t: c[1], s: 11 }], { border: BLACK, valign: "middle" });
  });
  banner(s, "2027년 2월 경영진 보고에서 1기 조합과 1호점 계약을 확정합니다");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
