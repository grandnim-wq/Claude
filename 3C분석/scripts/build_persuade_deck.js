// 회장 설득 자료(2026-12-29 2차 회의): 한식 5개 콘셉트 비교와 성공 가능성(2026-12-25 사용자 지시: 퍼센트 표기 유지), 김치요리 이유, 양식 중저가 패밀리레스토랑 이유, 승인 요청
// 도우미는 build_meeting2_deck.js와 같음. 실행: NODE_PATH=<node_modules> node build_persuade_deck.js <출력> [apply_theme.js]
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "60_퓨처랩_2차보고_설득자료.pptx";
const THEME_JS = process.argv[3];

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
pres.title = "퓨처랩 2차보고 설득자료";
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
      text: c.runs ? c.runs.map((r, k) => ({ text: r.t, options: { fontFace: F, bold: true, fontSize: r.s, color: r.c || BLACK, breakLine: k < c.runs.length - 1 } })) : c.t, options: {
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

const path = require("path");
const IMG = (f) => path.join(__dirname, "..", "20261224", "images", "deck", f);
function pic(s, f, x, y, w, h, cap) {
  s.addImage({ path: IMG(f), x, y, w, h });
  s.addShape(RECT, { x, y, w, h, fill: { type: "none" }, line: { color: "7F7F7F", width: 0.5 } });
  if (cap) txt(s, x, y + h + 0.01, w, 0.17, cap, 7.5, MID);
}
const SYM = { 3: "유리", 2: "보통", 1: "불리" }; // 2026-12-25 사용자 지시: 기호 대신 한글
const SYMC = { 3: BLUE, 2: BLACK, 1: MID };

// ---------- 1. 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addShape(RECT, { x: 0, y: 2.55, w: 10.83, h: 0.06, fill: { color: NAVY }, line: { color: NAVY } });
  txt(s, 0.8, 2.75, 9.23, 0.9, "퓨처랩 신규 브랜드 사업전개 승인 요청", 32);
  txt(s, 0.8, 3.65, 9.23, 0.45, "신규 한식 : 김치요리 / 신규 양식 : 중저가 패밀리레스토랑", 15, MID);
  s.addShape(RECT, { x: 0, y: 4.2, w: 10.83, h: 0.06, fill: { color: NAVY }, line: { color: NAVY } });
  txt(s, 0.8, 4.5, 9.23, 0.4, "2026. 12. 29  퓨처랩 사업부", 14);
}

// ---------- 2. 보고 요지 ----------
{
  const s = newSlide("1. 보고 요지 : 무엇이 특별한가", "보고 요지입니다. 신규 한식은 김치요리, 신규 양식은 중저가 패밀리레스토랑으로 승인을 요청드립니다.\n\n특별한 것은 메뉴가 아니라 고객이 겪는 경험입니다. 한식은 매장 가운데 솥과 철판에서 조리하는 장면, 양식은 눈앞에서 굽는 스퀘어 피자와 미국식 패밀리레스토랑 공간입니다.\n\n승인해 주시면 1월부터 메뉴 개발자 채용과 한식 점포 계약에 들어가고자 합니다.");
  headline(s, "퓨처랩은 익숙한 상품에 특별한 경험을 더한 신규 한식(김치요리)과 신규 양식(중저가 패밀리레스토랑)의 사업전개를 승인받아, 1월부터 메뉴 개발자 채용과 점포 계약에 착수하고자 함");
  const cols = [
    { head: "신규 한식 : 김치요리", x: L, rows: [
      ["특별한 경험", "솥과 철판을 활용한 조리 퍼포먼스", "매장 가운데 ㄷ자 닷지형 오픈 주방, 솥에서 고기를 꺼내 썰어 올림"],
      ["익숙한 상품", "점심 김치찌개, 저녁 김치구이", "점심 15,000원~, 저녁 20,000원~"],
      ["해야 하는 이유", "5개 콘셉트 중 성공 가능성 1위 (88%)", "17평 월 1.3억 운영 노하우, 육수 1종으로 유닛 표준화"],
      ["목표", "투자 5억, 월매출 1.2억, 월 순이익 1,500만원", "2027년 3~4월 오픈, 3개월 월 BEP 전환"],
    ] },
    { head: "신규 양식 : 중저가 패밀리레스토랑", x: L + 4.94, rows: [
      ["특별한 경험", "눈앞에서 굽는 스퀘어 피자 + 미국식 공간", "오픈 주방과 카운터 좌석, 주문 뒤 3분 30초~4분"],
      ["익숙한 상품", "피자 + 파스타 + 함박·목살 + 스테이크", "2인 3메뉴 약 35,000원"],
      ["해야 하는 이유", "성장 시장 + 한 번 성공시킨 상품", "코지하우스 49 → 85개 (2025 → 2026), 피자덕후 20평 월 2.2억"],
      ["목표", "투자 5억~7억, 월매출 1.3억~1.5억", "월 순이익 1,200만~1,500만원, 6~7월 오픈"],
    ] },
  ];
  cols.forEach((c) => {
    const w = 4.79;
    headerBox(s, c.x, 1.72, w, 0.42, c.head, NAVY, 13);
    c.rows.forEach((r, k) => {
      const y = 2.2 + k * 0.98, h = 0.9, tagW = 1.15;
      const red = k === 0;
      box(s, c.x, y, tagW, h, red ? RED : PALE, red ? RED : PALE);
      txt(s, c.x, y, tagW, h, r[0], 10, red ? WHITE : NAVY);
      box(s, c.x + tagW, y, w - tagW, h, WHITE, red ? RED : NAVY, 1);
      lines(s, c.x + tagW + 0.05, y, w - tagW - 0.1, h, [{ t: r[1], s: 11, c: red ? RED : BLACK }, { t: r[2], s: 9, c: MID }], 10, { after: 3 });
    });
  });
  note(s, "성공 가능성은 1호 선정 기준 배점 합산(사업부 평가, 4쪽). 삼산회관, 피자덕후 매출은 사업부 수치. 코지하우스 매장 수는 사업부 파악", 6.2);
  banner(s, "특별한 경험(찾아오는 이유) + 익숙한 상품(재방문하는 이유) = 랜드마크 매장");
}

// ---------- 3. 무엇이 특별한가 : 판단 기준 ----------
{
  const s = newSlide("2. 무엇이 특별한가 : 랜드마크 매장의 공통점", "회장님께서 특별한 것이 무엇이냐고 물으셨습니다.\n\n랜드마크가 된 한식 매장 다섯 곳을 보면 메뉴는 순대국, 삼겹살, 막국수, 감자탕처럼 익숙한 상품입니다. 달라진 것은 조리하는 장면과 내는 방식입니다.\n\n그래서 저희도 상품은 익숙한 것으로 두고, 조리 퍼포먼스와 공간에서 특별한 경험을 설계하고자 합니다.");
  headline(s, "랜드마크가 된 한식 매장 5곳은 익숙한 상품을 두고 조리와 제공 방식을 바꾼 공통점이 있으므로, 신규 브랜드는 조리 퍼포먼스와 공간에서 특별한 경험을 설계하고자 함");
  subhead(s, "익숙한 상품에 특별한 경험을 더한 매장 (사업부 선별 5곳)");
  table(s, [
    ["브랜드", "익숙한 상품", "특별한 경험", "확인된 지표"],
    ["청와옥", "순대국", "편백찜 정식, 유기 그릇, 한정식집 같은 공간", "2019년 1호점 → 직영 9곳 (2026)"],
    ["석암생소금구이", "삼겹살", "자체 개발 돌주물판, 얇게 겹친 천겹, 야장 분위기", "론칭 약 1년 만에 80개 돌파 (2026-06)"],
    ["고기리막국수", "막국수", "주문 뒤 제면, 들기름막국수", "1개 매장 하루 1,000명 이상"],
    ["전원 짚불 뼈구이", "감자탕 등뼈", "등뼈를 짚불에 굽는 직화구이", "리뷰 1.2만건 (2026-12)"],
    ["무구옥", "닭곰탕", "매장 안에 꺼내 놓은 솥 두 개", "안국 1호점(2025) → 성수 2호점, 대기 발생"],
  ], L, 2.08, CW, [1.75, 1.3, 3.68, 3.0], { rowH: 0.42, fontSize: 10.3, headSize: 11 });
  const y = 4.78, w = 4.79, h = 1.28;
  headerBox(s, L, y, w, 0.34, "신규 한식의 특별한 경험", RED, 11.5);
  box(s, L, y + 0.34, w, h - 0.34, WHITE, RED, 1);
  lines(s, L + 0.05, y + 0.34, w - 0.1, h - 0.34, [{ t: "솥과 철판을 활용한 조리 퍼포먼스", s: 12, c: RED }, { t: "매장 가운데 닷지형 오픈 주방에서 솥의 고기를 꺼내 썰어 올리고", s: 9.3 }, { t: "철판에서 김치구이를 구워 제공", s: 9.3 }], 10, { after: 2 });
  headerBox(s, L + 4.94, y, w, 0.34, "신규 양식의 특별한 경험", RED, 11.5);
  box(s, L + 4.94, y + 0.34, w, h - 0.34, WHITE, RED, 1);
  lines(s, L + 4.99, y + 0.34, w - 0.1, h - 0.34, [{ t: "눈앞에서 굽는 스퀘어 피자 + 미국식 패밀리레스토랑 공간", s: 12, c: RED }, { t: "오픈 주방 앞 카운터 좌석과 가족 부스석", s: 9.3 }, { t: "원형 피자와 다른 모양, 주문 뒤 3분 30초~4분", s: 9.3 }], 10, { after: 2 });
  note(s, "출처: 청와옥(채용 공고 2026-12), 석암생소금구이(CJ프레시웨이 보도자료), 고기리막국수(경기도 소식지), 전원 짚불 뼈구이(네이버 플레이스 2026-12-24), 무구옥(보도, 방문 후기)", 6.2);
  banner(s, "특별함의 기준 : 조리 퍼포먼스와 공간에서 만드는 고객경험");
}

// ---------- 4. 한식 5개 콘셉트 비교와 성공 가능성 ----------
// 2026-12-26 사용자 지시: 1호 선정 평가 배점(실행 기반 45)으로 재계산. 등급과 배점은 3C분석/20261226/등뼈요리/01_등뼈요리_사업성_검토.md 6장, amoje-hansik-candidate 스킬 5장 기준
// 세부 칸: 운영 실적 20, 개발 인력·레시피 15, 상반기 오픈 10 / 구매주기 12, 수요 방향 8 / 노동강도·확장성 20 / 특별한 경험 7.5, 메뉴와 가격 7.5
const W = [20, 15, 10, 12, 8, 20, 7.5, 7.5];
const HS = [
  { name: "김치요리", sc: [3, 3, 3, 3, 1, 3, 2, 3], memo: ["월 1.3억 운영", "개발·운영 경험", "3~4월 오픈", "점심·저녁", "찌개 -23.6%", "육수 1종, 1팩", "솥·철판 조리", "점심 15,000원~"], verdict: "1호 권고", pick: 1 },
  { name: "순대요리", sc: [1, 1, 1, 3, 2, 3, 1, 2], memo: ["경험 없음", "신규 채용", "채용 뒤 개발", "점심 국밥", "순대국 -17%", "순대 납품", "철판순대볶음", "1만원대"], verdict: "메뉴로 검토" },
  { name: "등뼈요리", sc: [1, 1, 1, 3, 3, 2, 2, 2], memo: ["경험 없음", "신규 채용", "채용 뒤 개발", "점심 뼈해장국", "뼈해장국 -3.6%", "삶기 6~8시간", "뼈찜", "결제 4만원대"], verdict: "2호 후보군" },
  { name: "두부요리", sc: [1, 1, 1, 3, 2, 2, 2, 1], memo: ["경험 없음", "신규 채용", "채용 뒤 개발", "점심 순두부", "순두부 -17%", "매장 제조 부담", "철판 두부구이", "1만~3만원대"], verdict: "1호의 사이드" },
  { name: "막국수·수육", sc: [1, 1, 1, 2, 3, 1, 3, 2], memo: ["경험 없음", "신규 채용", "채용 뒤 개발", "여름 편중", "막국수 -7.5%", "제면·수육 인력", "눈앞 제면", "2만원대"], verdict: "2호 후보군\n(매출 확인 뒤)" },
];
HS.forEach((r) => {
  const pts = r.sc.map((v, i) => ((v - 1) / 2) * W[i]);
  r.raw = pts.reduce((a, v) => a + v, 0);
  r.total = Math.round(r.raw);
  r.noBase = Math.round((pts.slice(3).reduce((a, v) => a + v, 0) / 55) * 100);
});
console.log(HS.map((r) => [r.name, r.raw, r.total, r.noBase].join(" ")).join(" | "));
{
  const s = newSlide("3. 신규 한식 : 5개 콘셉트 비교와 성공 가능성", "한식은 네 개 카테고리와 두부까지 다섯 개 콘셉트를 1호 선정 기준 네 가지로 평가했습니다. 2027년 3~4월에 여는 직영 1호점으로 무엇이 맞는지를 보는 표입니다.\n\n성공 가능성은 김치요리 88%, 순대요리 40%, 등뼈요리 38% 순입니다. 배점을 합산한 사업부 평가값입니다.\n\n실행 기반을 빼고 보면 김치요리 79%, 순대요리 72%, 등뼈요리 68%입니다. 아이템 자체의 차이는 크지 않고, 격차는 저희가 가진 운영 실적과 개발 인력에서 나옵니다. 그래서 김치요리를 1호로 권고드립니다.");
  headline(s, "한식 5개 콘셉트를 1호 선정 기준으로 평가하면 성공 가능성은 김치요리 88%, 순대요리 40%, 등뼈요리 38%이므로, 운영 실적과 개발 인력을 갖춘 김치요리를 1호로 런칭하고자 함");
  const B = { type: "solid", pt: 0.75, color: BLACK };
  const hc = (t, o = {}) => ({ text: t, options: Object.assign({ fontFace: F, bold: true, fontSize: 8.6, color: WHITE, fill: { color: NAVY }, align: "center", valign: "middle", border: B, margin: [1, 2, 1, 2] }, o) });
  const head1 = [hc("콘셉트", { rowspan: 2, fontSize: 9.5 }), hc("실행 기반 (45)", { colspan: 3, fontSize: 9.5 }), hc("구매주기·수요 (20)", { colspan: 2, fontSize: 9.5 }), hc("노동강도·\n확장성 (20)", { rowspan: 2 }), hc("브랜드·메뉴 콘셉트 (15)", { colspan: 2, fontSize: 9.5 }), hc("성공 가능성\n(실행 기반 제외)", { rowspan: 2 }), hc("판정", { rowspan: 2, fontSize: 9.5 })];
  const head2 = [hc("운영 실적\n(20)"), hc("개발 인력,\n레시피 (15)"), hc("상반기\n오픈 (10)"), hc("구매주기\n(12)"), hc("수요 방향\n(8)"), hc("특별한 경험\n(7.5)"), hc("메뉴와 가격\n(7.5)")];
  const body = HS.map((r) => {
    const fill = { color: r.pick ? "FFF2CC" : WHITE };
    const cell = (runs, o = {}) => ({ text: runs.map((x, k) => ({ text: x.t, options: { fontFace: F, bold: true, fontSize: x.s, color: x.c || BLACK, breakLine: k < runs.length - 1 } })), options: Object.assign({ fill, align: "center", valign: "middle", border: B, margin: [1, 2, 1, 2] }, o) });
    return [cell([{ t: r.name, s: 10.5, c: r.pick ? RED : BLACK }], { fill: { color: r.pick ? "FFF2CC" : GRAY } })]
      .concat(r.sc.map((v, i) => cell([{ t: SYM[v], s: 10, c: SYMC[v] }, { t: r.memo[i], s: 7.3 }])))
      .concat([cell([{ t: r.total + "%", s: 11, c: r.pick ? RED : BLACK }, { t: "(" + r.noBase + "%)", s: 9, c: r.pick ? RED : BLACK }]), cell([{ t: r.verdict, s: 9, c: r.pick ? RED : BLACK }])]);
  });
  s.addTable([head1, head2].concat(body), { x: L, y: 1.72, w: CW, colW: [0.98, 0.86, 0.86, 0.8, 0.84, 0.88, 0.9, 0.88, 0.9, 0.9, 0.93], rowH: [0.3, 0.36, 0.52, 0.52, 0.52, 0.52, 0.52], autoPage: false });
  box(s, L, 5.14, CW, 0.94, GRAY, GRAY);
  lines(s, L + 0.1, 5.14, CW - 0.2, 0.94, [
    { t: "실행 기반을 빼고 보면 김치요리 79%, 순대요리 72%, 등뼈요리 68% : 아이템의 차이는 작고, 격차는 사업부가 가진 운영 실적과 개발 인력에서 나옴", s: 9.8 },
    { t: "실행 기반에 45점을 둔 이유 : 2027년 3~4월 오픈(개발 기간 3개월 안팎), 신규 브랜드 1년 2개 상한, 이익 우선, 다른 후보는 개발자 신규 채용", s: 9.3 },
    { t: "김치요리의 약점은 수요 방향(검색 감소)이며, 저녁 구이 한 상과 조리 퍼포먼스로 보완 (5쪽)", s: 9.3, c: RED },
  ], 10, { after: 2 });
  note(s, "유리는 만점, 보통은 절반, 불리는 0점으로 계산, 괄호는 배점(합계 100). 성공 가능성(%)은 1호 선정 기준 배점을 합산한 사업부 평가값임(실행 기반 제외는 나머지 55점을 100으로 환산). 등뼈요리는 뼈해장국 + 뼈찜 구성 기준. 김치요리의 솥·철판 조리는 설계안. 수요 방향은 네이버 데이터랩 상대 지수. 순대요리는 특별한 경험이 낮아 독립 브랜드 대신 메뉴로 검토", 6.2);
  banner(s, "성공 가능성 : 김치요리 88% > 순대요리 40% > 등뼈요리 38%");
}

// ---------- 5. 김치요리를 해야 하는 이유 ----------
{
  const s = newSlide("3-1. 신규 한식 : 김치요리를 해야 하는 이유", "김치요리를 해야 하는 이유는 세 가지입니다.\n\n첫째, 다섯 콘셉트 중 유일하게 고매출 실적이 있습니다. 17평과 16평 매장에서 월 1.3억을 냈습니다.\n\n둘째, 육수 한 가지로 운영해 표준화와 확장이 쉽습니다. 셋째, 점심 찌개와 저녁 구이로 하루 두 번 팝니다.\n\n약점은 김치찌개 검색이 줄고 있다는 점입니다. 그래서 저녁 구이 한 상과 조리 퍼포먼스로 찾아오는 이유를 만들고, 6개월에 판정하고자 합니다.");
  headline(s, "김치요리는 5개 콘셉트 중 유일하게 고매출 운영 실적(17평 월 1.3억)이 있고 육수 1종으로 유닛 표준화가 가능하므로, 수요 감소는 저녁 구이 한 상과 조리 퍼포먼스로 보완하고자 함");
  const cw = 3.15, gap = 0.14;
  const R = [
    { head: "① 검증된 고매출 운영 노하우", big: "17평 월 1.3억", lines: ["삼산회관 교대점 17평, 말죽거리점 16평", "백채김치찌개 점포 평균의 3.9배", "다른 4개 콘셉트는 운영 경험 없음"] },
    { head: "② 유닛 표준화와 확장성", big: "육수 1종, 1팩 제품화", lines: ["끓이는 공정 중심, 1팩 제품은 1호점에서 개발", "백화점·컨세션 이식은 화구와 1팩 제품이 조건 (판단)", "막국수는 제면, 수육은 따로 삶는 공정이 추가"] },
    { head: "③ 하루 두 번 파는 상품군", big: "점심 찌개 + 저녁 구이", lines: ["점심 15,000원~, 저녁 20,000원~", "여름과 겨울의 검색 차이가 작음", "막국수는 여름 검색이 겨울의 약 3배"] },
  ];
  R.forEach((r, i) => {
    const x = L + i * (cw + gap);
    headerBox(s, x, 1.72, cw, 0.36, r.head, NAVY, 11);
    box(s, x, 2.08, cw, 2.08, WHITE, NAVY, 1);
    txt(s, x + 0.05, 2.16, cw - 0.1, 0.5, r.big, 17, RED);
    lines(s, x + 0.08, 2.7, cw - 0.16, 1.4, r.lines, 10, { after: 5 });
  });
  const y = 4.32;
  headerBox(s, L, y, 1.5, 1.74, "약점과 대응", RED, 11.5);
  table(s, [
    ["약점 (확인된 사실)", "대응"],
    ["김치찌개 검색 -23.6% (전년 대비), 찌개류 섭취 -9.0%", "저녁 김치구이·김치찜 한 상으로 객단가 확보 (도담 김치찜 한 상 : 테이블 결제 5만원대)"],
    ["김치찌개 브랜드 다수 (백채 점포 평균 월 3,350만원)", "솥과 철판 조리 퍼포먼스, 닷지형 오픈 주방으로 찾아오는 이유 설계"],
    ["30평대 매장 실적은 없음 (실적은 17평, 16평)", "3개월 월 BEP 전환, 6개월 판정으로 계속과 조정 결정"],
  ], L + 1.5, y, CW - 1.5, [3.9, 4.33], { rowH: 0.435, fontSize: 9.3, headSize: 10 });
  note(s, "출처: 삼산회관, 백채김치찌개(부가세 포함)는 사업부 수치. 검색은 네이버 데이터랩 상대 지수(2026년 1~11월), 섭취는 2027 식품외식산업전망 보도. 도담은 네이버 플레이스(2026-12-24)", 6.2);
  banner(s, "고매출 운영 노하우 + 육수 1종 표준화 + 점심·저녁 상품군 = 김치요리");
}

// ---------- 6. 한식 특별한 경험 ----------
{
  const s = newSlide("3-2. 신규 한식 : 특별한 경험", "한식의 특별한 경험입니다. 그림은 콘셉트 시안입니다.\n\n매장 가운데에 닷지형 오픈 주방을 두고, 솥에서 고기를 꺼내 썰어 올리고 철판에서 김치구이를 굽습니다. 기존 조리 방식에서 육수통을 솥으로 바꾸고, 주문마다 고기를 써는 작업이 더해집니다.\n\n1호점은 30평대, 투자 5억, 3~4월 오픈이 목표입니다.");
  headline(s, "신규 한식은 실적이 확인된 김치찌개·김치구이 상품군에 매장 가운데 ㄷ자 닷지형 오픈 주방을 접목하고, 솥과 철판을 활용한 조리 퍼포먼스를 대표 장면으로 설계하고자 함");
  pic(s, "h_center.jpg", L, 1.72, 4.9, 4.39, "AI 생성 시안 (센터 주방과 홀 전경). 상호는 미정");
  const x = L + 5.05, w = CW - 5.05;
  headerBox(s, x, 1.72, w, 0.36, "대표 장면", RED, 11.5);
  box(s, x, 2.08, w, 0.82, WHITE, RED, 1);
  lines(s, x + 0.05, 2.08, w - 0.1, 0.82, [{ t: "솥과 철판을 활용한 조리 퍼포먼스", s: 13, c: RED }, { t: "주문마다 솥에서 고기를 꺼내 썰어 올리는 김치찌개", s: 9.5 }], 10, { after: 3 });
  const rows = [
    ["조리", "솥에서 고기를 꺼내 썰어 올림", "기존 육수통을 솥으로 교체, 약불에 데움"],
    ["주방", "매장 가운데 ㄷ자 닷지형 오픈 주방", "홀주방 3평, 뒤로 백주방 5평 연결"],
    ["좌석", "주방을 둘러싼 카운터 1인 좌석", "입구에서 정면으로 주방이 보임"],
    ["저녁", "철판 김치구이 (돼지, 해물)", "철판 들기름 두부구이, 김치찜 정식"],
    ["목표", "투자 5억, 월매출 1.2억", "월 순이익 1,500만원, 3~4월 오픈"],
  ];
  rows.forEach((r, k) => {
    const y = 3.02 + k * 0.63, h = 0.57, tagW = 0.75;
    box(s, x, y, tagW, h, PALE, PALE); txt(s, x, y, tagW, h, r[0], 10, NAVY);
    box(s, x + tagW, y, w - tagW, h, WHITE, NAVY, 1);
    lines(s, x + tagW + 0.04, y, w - tagW - 0.08, h, [{ t: r[1], s: 10 }, { t: r[2], s: 8.6, c: MID }], 10, { after: 0 });
  });
  banner(s, "익숙한 김치찌개·김치구이 + 솥과 철판 조리 퍼포먼스 + 닷지형 오픈 주방");
}

// ---------- 7. 양식 : 해야 하는 이유 ----------
{
  const s = newSlide("4. 신규 양식 : 중저가 패밀리레스토랑을 해야 하는 이유", "양식은 중저가 패밀리레스토랑입니다. 해야 하는 이유는 세 가지입니다.\n\n시장이 커지고 있고, 코지하우스와 갓잇이 가족 외식 주거상권에서 빠르게 늘었습니다. 저희는 피자덕후로 한 번 성공시킨 상품이 있습니다.\n\n다만 같은 가격대에서 줄어든 브랜드도 있습니다. 그래서 대표 메뉴와 1만원대 진입 메뉴를 먼저 세우고자 합니다.");
  headline(s, "중저가 패밀리레스토랑은 시장과 선도 브랜드(코지하우스, 갓잇)가 함께 성장하고 있고 퓨처랩은 한 번 성공시킨 스퀘어 피자 노하우가 있으므로, 신규 양식을 이 시장에 런칭하고자 함");
  const T = [
    { head: "① 성장하는 시장", big: "8,961억 → 1조 1,263억", sub: "패밀리레스토랑 시장 (2023 → 2025)", lines: ["2년간 약 26% 성장 (계산)", "2026년 전망 1조 1,742억 (유로모니터)"] },
    { head: "② 성장하는 선도 브랜드", big: "코지하우스 49 → 85개", sub: "2025 → 2026, 점당 평균 월 1억 289만원", lines: ["갓잇 70개, 직영점 월 1.5억 수준 (점당 평균 7,927만원)", "가족 외식 고밀 주거상권 중심 출점"] },
    { head: "③ 퓨처랩 보유 노하우", big: "20평 월매출 2.2억", sub: "피자덕후 (압구정로데오, 방송 9회)", lines: ["스퀘어 피자(디트로이트 스타일) 개발자, 실무자 확보 가능", "도우를 미리 구워 주문 뒤 3분 30초~4분 굽기"] },
  ];
  const cw = 3.15, gap = 0.14;
  T.forEach((r, i) => {
    const x = L + i * (cw + gap);
    headerBox(s, x, 1.72, cw, 0.36, r.head, NAVY, 11);
    box(s, x, 2.08, cw, 2.12, WHITE, NAVY, 1);
    txt(s, x + 0.05, 2.14, cw - 0.1, 0.48, r.big, 16, RED);
    txt(s, x + 0.05, 2.62, cw - 0.1, 0.28, r.sub, 9.5, MID);
    lines(s, x + 0.08, 2.95, cw - 0.16, 1.2, r.lines, 10, { after: 5 });
  });
  const y = 4.36;
  headerBox(s, L, y, 1.5, 1.7, "유의점과 대응", RED, 11.5);
  table(s, [
    ["유의점 (확인된 사실)", "대응"],
    ["같은 가격대에서 감소한 브랜드 : 서가앤쿡 93개(2019) → 43개(2025), 샤이바나 25개(2023) → 11개(2025)", "메뉴군마다 차별점 설정 : 스퀘어 피자, 함박 원플레이트, 프리미엄 스테이크"],
    ["양식 패밀리 5개 브랜드 고객의 76%가 연 1회 결제 (농협카드, 보도)", "1만원대 진입 메뉴와 카운터 1~2인석으로 평일 재방문 확보"],
    ["소고기 원육 가격 상승 (미국산 척아이롤)", "함박, 목살을 주력으로 두고 스테이크는 중고가로 구성"],
  ], L + 1.5, y, CW - 1.5, [3.9, 4.33], { rowH: 0.425, fontSize: 9.3, headSize: 10 });
  note(s, "출처: 유로모니터(보도 인용), 정보공개서 집계(코지하우스·갓잇 점당 평균, 서가앤쿡, 샤이바나). 시장 규모는 패밀리레스토랑 전체 값. 코지하우스·갓잇 매장 수와 직영점 매출, 피자덕후 매출은 사업부 파악", 6.2);
  banner(s, "성장 시장 + 선도 브랜드의 검증된 수요 + 한 번 성공시킨 상품 = 신규 양식");
}

// ---------- 8. 벤치마킹 3개 브랜드 ----------
{
  const s = newSlide("4-1. 신규 양식 : 코지하우스, 빗쿠리동키, 사이제리아", "기준으로 삼은 브랜드는 세 곳입니다.\n\n코지하우스에서는 넓고 분위기 있는 공간과 가격 구성을, 빗쿠리동키에서는 함박 원플레이트 한 가지 규격을, 사이제리아에서는 낮은 진입 가격에 사이드와 주류를 더하는 구성을 가져옵니다.\n\n사이제리아의 가격과 빗쿠리동키의 공장 체계는 물량이 전제라 가져오지 않습니다.");
  headline(s, "신규 양식은 코지하우스의 공간과 가격 구성, 빗쿠리동키의 함박 원플레이트, 사이제리아의 사이드·주류 구성을 벤치마킹하고, 스퀘어 피자를 더해 차별화하고자 함");
  const pw = 3.15, gap = 0.14, ph = 1.3;
  [["y_cozy1.jpg", "코지하우스 (한국)"], ["y_bik1.jpg", "빗쿠리동키 (일본)"], ["y_sai1.jpg", "사이제리아 (일본)"]].forEach((p, i) => {
    const x = L + i * (pw + gap);
    s.addImage({ path: IMG(p[0]), x, y: 1.72, w: pw, h: ph, sizing: { type: "cover", w: pw, h: ph } });
    s.addShape(RECT, { x, y: 1.72, w: pw, h: ph, fill: { type: "none" }, line: { color: "7F7F7F", width: 0.5 } });
    headerBox(s, x, 1.72 + ph, pw, 0.3, p[1], NAVY, 10.5);
  });
  table(s, [
    ["구분", "코지하우스", "빗쿠리동키", "사이제리아"],
    ["현황", "49 → 85개 (2025 → 2026), 점당 평균 월 1억 289만원", "349점 (직영 129점, 2026년 11월)", "1,765점, 매출 3,015억엔 (2026년 8월기)"],
    ["성공 요인", "넓고 분위기 있는 공간에서 중저가 메뉴 판매, 주거상권", "함박 원플레이트 1규격 (S 970엔), 사이즈 3단계", "밀라노풍 도리아 320엔, 객단가 860엔의 저가 구성"],
    ["가져올 것", { t: "공간 연출, 진입 메뉴와 상위 메뉴의 가격 구성", c: RED }, { t: "함박 원플레이트, 패티 1팩 제품화 순서", c: RED }, { t: "낮은 진입 가격 + 사이드·주류로 객단가 상승", c: RED }],
    ["가져오지 않는 것", "90평 대형 매장 (1호점은 40~60평에서 상품 검증)", "자체 공장 8곳과 로드사이드 부지", "저가 가격표 (자체 공장과 1,000점 물량이 전제)"],
  ], L, 3.44, CW, [1.3, 2.81, 2.81, 2.81], { rowH: 0.52, fontSize: 9.3, headSize: 10.5 });
  note(s, "출처: 코지하우스(매장 수는 사업부 파악, 점당 평균은 정보공개서 집계), 빗쿠리동키(아레프 공시, 2026-11-30), 사이제리아(결산 자료, 2026년 8월기). 사진은 각 사 매장 보도·공식 사진", 6.2);
  banner(s, "코지하우스 공간 + 빗쿠리동키 함박 + 사이제리아 사이드·주류 + 피자");
}

// ---------- 9. 양식 특별한 경험과 목표 ----------
{
  const s = newSlide("4-2. 신규 양식 : 특별한 경험과 목표", "양식의 특별한 경험입니다. 그림은 콘셉트 시안입니다.\n\n오픈 주방에서 스퀘어 피자를 굽고, 주방 앞에는 카운터 좌석, 벽 쪽에는 가족 부스석을 둡니다. 메뉴군마다 차별점을 두고 저녁에는 프리미엄 스테이크와 주류로 객단가를 올립니다.\n\n목표는 월매출 1.3억에서 1.5억, 월 순이익 1,200만에서 1,500만원이고, 송파·잠실에 6~7월 오픈하고자 합니다.");
  headline(s, "신규 양식은 미국식 패밀리레스토랑 공간에 오픈 주방과 카운터 좌석을 접목하고 메뉴군별 차별점을 두어, 월매출 1.3억~1.5억과 월 순이익 1,200만~1,500만원을 목표로 함");
  pic(s, "y_scene.jpg", L, 1.72, CW, 2.5, "AI 생성 시안. 상호와 메뉴판 가격은 확정 전");
  const cw = 2.32, gap = 0.15, y = 4.5;
  const C = [
    ["공간", ["오픈 주방과 카운터 좌석", "가족 부스석 (주말 3~4인)"]],
    ["메뉴", ["스퀘어 피자, 미국식 파스타", "함박·목살, 프리미엄 스테이크"]],
    ["가격", ["2인 3메뉴 약 35,000원", "저녁은 주류와 스테이크로 상승"]],
    ["목표", ["월매출 1.3억~1.5억", "월 순이익 1,200만~1,500만원", "투자 5억~7억, 6~7월 오픈"]],
  ];
  C.forEach((c, i) => {
    const x = L + i * (cw + gap);
    headerBox(s, x, y, cw, 0.34, c[0], i === 3 ? RED : NAVY, 11);
    box(s, x, y + 0.34, cw, 1.2, WHITE, i === 3 ? RED : NAVY, 1);
    lines(s, x + 0.05, y + 0.34, cw - 0.1, 1.2, c[1], 10, { after: 6 });
  });
  note(s, "가격과 목표는 사업부 설계값(직영점 기준). 월 1.3억은 하루 약 223명, 2인 111테이블이 필요(계산). 면적별 투자는 40평 5억, 50평 6억, 60평 7억 3개 안(면적은 점포 탐색 뒤 확정). 월매출에는 배달·포장 10% 포함", 6.2);
  banner(s, "미국식 공간 + 오픈 주방 + 메뉴군별 차별점 = 월 순이익 1,200만~1,500만원");
}

// ---------- 10. 투자와 목표, 승인 요청 ----------
{
  const s = newSlide("5. 투자와 목표, 승인 요청", "마지막으로 투자와 목표, 승인 요청 사항입니다.\n\n한식은 투자 5억에 월매출 1.2억, 양식은 투자 5억에서 7억에 월매출 1.3억에서 1.5억이 목표입니다. 두 브랜드 모두 3개월에 월 BEP 전환, 6개월에 영업장이익률 10%를 기준으로 판정하겠습니다. 2027년 투자 합계는 10억에서 12억입니다.\n\n오늘 승인을 요청드리는 것은 세 가지입니다. 한식 1호 김치요리 콘셉트와 점포 계약 착수, 양식 콘셉트, 그리고 메뉴 개발자 2명 채용입니다.");
  headline(s, "퓨처랩은 신규 한식과 신규 양식의 콘셉트를 이번 회의에서 확정하고, 3개월 월 BEP 전환과 6개월 판정을 기준으로 1월부터 메뉴 개발자 채용과 점포 계약에 착수하고자 함");
  table(s, [
    ["구분", "신규 한식 : 김치요리", "신규 양식 : 중저가 패밀리레스토랑"],
    ["특별한 경험", "솥과 철판 조리 퍼포먼스, 닷지형 오픈 주방", "눈앞에서 굽는 스퀘어 피자, 미국식 공간"],
    ["1호점", "30평대, 안국·북촌 or 잠실·여의도", "40~60평, 송파·잠실 주민 동선"],
    ["투자", "5억 (시설 2억, 권리금 1.5억, 보증금 1.5억은 회수 자산)", "5억~7억 (40평 5억, 50평 6억, 60평 7억)"],
    ["목표", "월매출 1.2억, 월 순이익 1,500만원 (12.5%)", "월매출 1.3억~1.5억, 월 순이익 1,200만~1,500만원 (9.2~10%)"],
    ["회수와 합계", "시설 투자금 2억은 2년 내 회수", "2027년 투자 합계 10억~12억 (2개 브랜드, 계산)"],
    ["일정", "1~2월 점포 계약, 3~4월 오픈", "2~3월 점포 계약, 6~7월 오픈"],
    ["판정 기준", { t: "3개월 : 월 BEP 전환 (BEP 매출은 임대 조건 확정 뒤 산정, 추정 월 8,000만~1억원) / 6개월 : 영업장이익률 10% 기준으로 계속 또는 메뉴·가격 조정 결정 / 손실 상한 금액은 1월 협의로 확정", colspan: 2 }],
  ], L, 1.74, CW, [1.4, 4.165, 4.165], { rowH: 0.345, fontSize: 9.5, headSize: 10.5 });
  const y = 4.86, w = 3.15, gap = 0.14;
  [["승인 요청 ①", "신규 한식 1호 : 김치요리", "콘셉트 확정, 1~2월 점포 계약 착수 (투자 5억)", "2호 후보는 등뼈요리, 막국수·수육"], ["승인 요청 ②", "신규 양식 : 중저가 패밀리레스토랑", "콘셉트 확정", "면적과 투자(5억~7억)는 2~3월 점포 탐색 뒤 확정"], ["승인 요청 ③", "메뉴 개발자 2명 채용 (1~2월)", "한식 1명, 양식 1명", "1월 채용 착수"]].forEach((r, i) => {
    const x = L + i * (w + gap);
    headerBox(s, x, y, w, 0.34, r[0], RED, 11.5);
    box(s, x, y + 0.34, w, 0.92, WHITE, RED, 1);
    lines(s, x + 0.05, y + 0.34, w - 0.1, 0.92, [{ t: r[1], s: 11.5, c: RED }, { t: r[2], s: 9.3, c: BLACK }, { t: r[3], s: 9, c: MID }], 10, { after: 2 });
  });
  note(s, "투자와 목표는 사업부 설정값(원가율, 임대료 확정 전). 이익률은 월 순이익 ÷ 월매출(계산). 표준 손익 모델의 영업장이익률은 10%. 한식 시설 투자 2억은 인테리어 1.5억, 주방설비 3,000만원, 기타공사 2,000만원", 6.24);
  banner(s, "이번 회의 : 한식 1호 김치요리, 양식 콘셉트, 메뉴 개발자 채용 승인");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) { const { applyTheme } = require(THEME_JS); await applyTheme(OUT, THEME); }
  console.log("written", OUT);
})();
