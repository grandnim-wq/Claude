const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "19_퓨처랩_신규브랜드_사업계획.pptx";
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
pres.title = "등뼈요리 한식 후보";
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

// ---------- 사진 자리, 일정 막대 도우미 ----------
const PH_FILL = "EDEDED", PH_LINE = "A6A6A6", PH_TXT = "7F7F7F";

// ---------- 등뼈요리 한식 후보 (2026-12-29 2차 회의, 한식 후보군 비교용 2쪽) ----------
// 원본: 01_등뼈요리_사업성_검토.md / 실행: NODE_PATH=<pptxgenjs node_modules> node build_deungppyeo_deck.js <out.pptx> <apply_theme.js>
const path = require("path");
const IMG_NEW = path.join(__dirname, "images");
const IMG_OLD = path.join(__dirname, "..", "..", "20261224", "images", "hansik_hot");
function img(s, file, x, y, w, h) {
  s.addImage({ path: file, x, y, w, h, sizing: { type: "cover", w, h } });
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { type: "none" }, line: { color: BLACK, width: 0.75 } });
}
function cap(s, x, y, w, text, size = 9.5, color = BLACK) {
  s.addText(text, { x, y, w, h: 0.26, fontFace: F, fontSize: size, bold: true, color, align: "center", valign: "middle", margin: 0, isTextBox: true });
}
function stat(s, x, y, w, h, big, small, color = NAVY) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: GRAY }, line: { color: BLACK, width: 0.75 } });
  s.addText([
    { text: big, options: { fontFace: F, fontSize: 13, bold: true, color, breakLine: true } },
    { text: small, options: { fontFace: F, fontSize: 8.5, bold: true, color: BLACK } },
  ], { x, y, w, h, align: "center", valign: "middle", margin: 2, isTextBox: true });
}
function foot(s, text) {
  s.addText(text, { x: L, y: 6.29, w: CW, h: 0.2, fontFace: F, fontSize: 7.5, bold: true, color: MID, align: "center", valign: "middle", margin: 0, isTextBox: true });
}
const G = (t) => ({ t, c: BLUE });

// 1쪽: 시장 현황과 제안 구성
{
  const s = newSlide("1. 한식 2호 후보 : 등뼈요리",
    "2차 보고 덱(50) 5, 6쪽 ④ 등뼈요리와 설득 자료(60) 4쪽 ② 등뼈요리의 기준을 바꾼 상세 장. 기존안은 뼈구이 전문점(등뼈 직화구이 + 점심 뼈해장국), 수정안은 뼈해장국·감자탕 전문점이 기본이고 뼈찜 또는 뼈구이를 함께 파는 구성(2026-12-26 사용자 지시). 근거는 01_등뼈요리_사업성_검토.md 1~4장. 가맹 점포 1,090 → 1,264개(+16%)는 점포가이드 정보공개서 요약 88개 브랜드 합산(2023년 말 → 2025년 말, 공정위 원문 미대조). 주문 1위와 1회 결제 금액은 네이버 플레이스 2026-12-26 조회(주간 값, 결제 금액은 만원 단위 구간이고 시간대 구분과 표본 표기가 없음). 8곳은 결제 데이터가 보이는 매장으로 복합 판매 5곳(골수 30%, 뼈우림 55%, 무한 32%, 한남동감자탕 본점과 2호지점)과 뼈구이를 간판에 건 가맹형 3곳(불탄왕 마곡 37%, 동네맛집 구의 22%, 불탄왕 구월은 순위만 표기). 뼈해장국이 1위가 아닌 2곳은 한남동감자탕. 검색은 네이버 데이터랩 상대 지수 2024 → 2026년. 표의 전골·뼈해장국 매장은 오준이네감자탕(결제 2만원대)과 동원집(3만원대), 뼈찜은 한남동감자탕 본점과 2호지점(본점 주문 1위 찜볶음밥, 2위 뼈찜. 2호지점은 1위 감자탕), 뼈구이는 전원 짚불 뼈구이(5만원대)와 을지백탄뼈구이(6만원대). 가격은 참고 매장 가격대에 맞춘 제안값. 쟁반 제공과 볶음밥은 한남동감자탕이 먼저 하고 있고, 손님 앞에서 건져 쌓고 양념을 끼얹는 방식은 설계안(03_등뼈요리_브랜드콘셉트.md, 같은 방식의 매장은 조사 범위에서 확인 못함, 맛이 나오지 않으면 웍 조리로 돌아감). 뼈찜 판매 17개는 확인한 가맹 브랜드 18개 가운데 값(네이버 검색 화면 요약). 30평대 월 약 7,900만원은 44석, 점심 2.5회전 13,000원, 저녁 32테이블 중 요리 20테이블 45,000원과 식사 12테이블 25,000원, 30일 가정 계산값. 토실감자탕 여의도국회점(2026-12, 끓이고 굽고 찌는 등뼈)이 같은 구성의 선행 매장(스포츠경향 2026-12-17). 사진: 뼈해장국은 일등식당(비짓서울), 뼈찜은 한남동감자탕(머니S 2026-04-16). 대표 장면 시안은 03 문서의 지시문으로 생성한 뒤 아래 사진과 교체.");
  headline(s, "감자탕 가맹 점포는 2년간 16% 늘었고 결제 데이터가 보이는 매장 8곳 중 6곳은 주문 1위가 뼈해장국이므로, 등뼈요리는 점심 뼈해장국에 저녁 쟁반 뼈찜을 더한 상품군으로 제안하고자 함");
  subhead(s, "뼈해장국·감자탕 시장 현황과 제안 구성");
  const px = L, pw = 3.05;
  img(s, path.join(IMG_NEW, "bbyeo_ildeung_haejangguk_close_visitseoul.jpg"), px, 2.14, pw, 1.78);
  cap(s, px, 3.93, pw, "점심 뼈해장국 (참고 사진 일등식당, 비짓서울)", 8.5);
  img(s, path.join(IMG_OLD, "gamja_hannamdong_gamjatang_ppyeojjim_sidae.jpg"), px, 4.22, pw, 1.78);
  cap(s, px, 6.01, pw, "저녁 쟁반 뼈찜 (참고 사진 한남동감자탕, 머니S)", 8.5);
  const tx = px + pw + 0.2, tw = CW - pw - 0.2;
  const sw = (tw - 0.2) / 3;
  stat(s, tx, 2.14, sw, 0.62, "1,090 → 1,264개", "가맹 88개 브랜드 점포 (2023 → 2025년)");
  stat(s, tx + sw + 0.1, 2.14, sw, 0.62, "8곳 중 6곳", "주문 1위가 뼈해장국", RED);
  stat(s, tx + (sw + 0.1) * 2, 2.14, sw, 0.62, "-3.6%", "뼈해장국 검색 (맛집 전체 -26.3%)");
  table(s, [
    ["매장 유형", "결제가 확인된 매장", "대표 메뉴와 가격", "1회 결제"],
    ["전골·뼈해장국", "오준이네감자탕, 동원집", "뼈국 12,000원\n감자탕 소 32,000원", "2만~3만원대"],
    [{ t: "뼈찜 시그니처", c: RED }, "한남동감자탕 본점, 2호지점", "뼈찜 2인 36,000원\n본점 주문 1위 찜볶음밥", { t: "4만원대", c: RED }],
    ["뼈구이 전문", "전원 짚불 뼈구이, 을지백탄뼈구이", "뼈구이 소 38,000~39,000원\n점심 뼈해장국·정식 13,000원", "5만~6만원대"],
  ], tx, 2.86, tw, [1.25, 2.03, 2.1, 1.1], { fontSize: 9.5, headSize: 10, rowH: [0.3, 0.48, 0.48, 0.48], margin: [2, 3, 2, 3] });
  const cy = 4.72, cw3 = (tw - 0.2) / 3, ch = 1.52;
  card(s, tx, cy, cw3, ch, "익숙한 상품", [
    { t: "점심 뼈해장국 12,000원", s: 10.5, c: RED, after: 4 },
    { t: "순살, 얼큰 13,000원", s: 9.5, after: 2 },
    { t: "월별 검색 편차 1.18배", s: 9.5 },
  ], NAVY, { size: 9.5 });
  card(s, tx + cw3 + 0.1, cy, cw3, ch, "특별한 경험 (설계안)", [
    { t: "쟁반 뼈찜 2인 36,000원~", s: 10.5, c: RED, after: 4 },
    { t: "손님 앞에서 등뼈를 쟁반에 쌓고", s: 9.5, after: 2 },
    { t: "붉은 양념을 끼얹어 냄", s: 9.5, after: 2 },
    { t: "닷지 철판 볶음밥으로 마무리", s: 9.5 },
  ], NAVY, { size: 9.5 });
  card(s, tx + (cw3 + 0.1) * 2, cy, cw3, ch, "남은 과제", [
    { t: "뼈찜은 가맹 18개 중 17개 판매", b: true, s: 8.5, c: RED, after: 3 },
    { t: "30평대 월 약 7,900만원(계산)", b: true, s: 8.5, after: 3 },
    { t: "삶기 6~8시간, 조리 경험 없음", b: true, s: 8.5, after: 3 },
  ], NAVY, { size: 9.5 });
  foot(s, "점포 수는 정보공개서 집계(88개 브랜드 합산), 주문·결제는 네이버 플레이스 2026-12-26 조회(결제는 구간값, 시간대 구분 없음), 검색은 네이버 데이터랩 2024 → 2026년. 가격은 제안값");
  banner(s, "점심 뼈해장국 + 저녁 쟁반 뼈찜 = 한식 2호 후보 제안");
}

// 2쪽: 김치요리와 같은 기준의 비교 (4개 기준, 2026-12-26 사용자 지정 배점)
{
  const s = newSlide("2. 등뼈요리 : 김치요리와 비교",
    "배점은 2026-12-26 사용자 지정 4개 기준(구매주기·수요 25, 브랜드 콘셉트·메뉴 콘셉트 25, 노동강도·확장성 20, 보유 노하우 30). 기존 6개 기준을 묶어 옮김: 구매주기·수요 25 = 구매주기 15 + 수요 방향 10, 브랜드 콘셉트·메뉴 콘셉트 25 = 특별한 경험(화제성) 12.5 + 메뉴와 가격 구성(객단가 구조) 12.5(묶는 방식은 분석 판단, 사용자 확인 필요). 유리 만점, 보통 절반, 불리 0. 근거는 01_등뼈요리_사업성_검토.md 5, 6장. 김치요리 15 + 18.75 + 20 + 30 = 83.75점 → 84%, 노하우 제외 53.75 ÷ 70 = 77%. 등뼈요리 수정안(뼈해장국 + 뼈찜) 25 + 12.5 + 10 + 0 = 47.5점 → 48%, 노하우 제외 68%. 기존안(뼈구이 전문점) 17.5 + 25 + 10 + 0 = 52.5점 → 53%, 75%. 옛 배점(6개 기준, 노하우 25)으로는 김치요리 83%, 수정안 50%, 기존안 58%이며 설득 자료(60) 4쪽은 옛 배점 값. 수정안에서 바뀐 칸은 구매주기(보통 → 유리: 기본 상품이 점심 뼈해장국), 특별한 경험(유리 → 보통: 시그니처 메뉴가 뼈구이에서 뼈찜으로), 메뉴와 가격 구성(유리 → 보통: 5만~6만원대는 뼈구이 전문점 값이고 복합 판매 매장에서는 4만원대만 확인). 노동강도·확장성은 보통: 그릴과 덕트는 빠지나 삶기 6~8시간, 새벽 조리, 뼈 잔반이 남고 수육을 시그니처에서 내린 판단(2026-12-24)과 같은 종류의 부담. 1팩 납품이 확보되면 유리로 올라 58%(82%). 보유 노하우는 불리 확정(등뼈요리 메뉴 개발자는 새로 채용해 처음부터 개발, 2026-12-26 사용자). 2안(뼈구이를 더함)은 25 + 18.75 + 0 + 0 = 44%(63%), 3안(둘 다 상시 판매)도 44%이고 주방 부담은 더 큼. 다른 후보는 설득 자료와 닭요리 검토의 등급을 그대로 두고 배점만 바꿔 계산: 닭한마리칼국수 48%, 순대요리 46%, 막국수·수육 36%, 두부요리 36%. 김치찌개 검색 -23.6%는 설득 자료의 전년 동기 대비 값이고 뼈해장국과 같은 기준(2024 → 2026년)으로는 -37.6%, 등급은 같음. 월 약 7,900만원은 30평대 44석 계산값(1쪽 노트), 영업장이익 약 790만원은 아모제 표준 손익의 10%를 그대로 넣은 전제값이며 원가율, 인건비, 임대료는 미확인. 시설 투자금 2억원(김치요리 파일럿샵과 같다고 가정) ÷ 790만원 = 약 25개월. 삼산회관 월 1.3억은 사용자 확인 값. 백화점 식당가의 감자탕·뼈찜 입점 선례는 검색 기준 확인 못함.");
  headline(s, "4개 기준으로 평가한 성공 가능성은 등뼈요리 48%, 김치요리 84%이고 30평대 월매출 계산값도 목표의 66%이므로, 1호는 김치요리로 유지하고 등뼈요리는 2호 후보군에 두고자 함");
  subhead(s, "김치요리와 같은 기준의 비교 (4개 기준, 배점 100)");
  const gc = (g) => (g === "유리" ? BLUE : (g === "불리" ? RED : BLACK));
  const one = (g, why) => ({ lines: [{ t: g, s: 10, c: gc(g), after: 1 }, { t: why, s: 8.5 }] });
  const pt = (t, c = BLACK) => ({ t, c });
  table(s, [
    ["기준 (배점)", "세부 (배점)", "김치요리", "등뼈요리 수정안\n(뼈해장국 + 뼈찜)", "등뼈요리 기존안\n(뼈구이 전문점)", "수정안 점수"],
    [{ t: "구매주기·수요\n(25)", fill: GRAY }, "구매주기 (15)", one("유리", "점심 찌개, 저녁 구이"), one("유리", "주문 1위가 점심 뼈해장국"), one("보통", "저녁 중심"), pt("25 / 25", BLUE)],
    [{ t: "", fill: GRAY }, "수요 방향 (10)", one("불리", "김치찌개 검색 -23.6%"), one("유리", "뼈해장국 검색 -3.6%"), one("유리", "뼈구이 -8%"), ""],
    [{ t: "브랜드 콘셉트·\n메뉴 콘셉트 (25)", fill: GRAY }, "특별한 경험 (12.5)", one("보통", "솥·철판 조리 (설계안)"), one("보통", "뼈찜은 가맹 18개 중 17개 판매"), one("유리", "직화구이"), pt("12.5 / 25")],
    [{ t: "", fill: GRAY }, "메뉴와 가격 (12.5)", one("유리", "점심 15,000원~"), one("보통", "점심 12,000원~, 1회 결제 4만원대"), one("유리", "저녁 결제 5만원대"), ""],
    [{ t: "노동강도·확장성\n(20)", fill: GRAY }, "공정, 1팩, 설비", one("유리", "육수 1종, 1팩 가능"), one("보통", "삶기 6~8시간, 그릴은 제외"), one("보통", "그릴 인력, 배기"), pt("10 / 20")],
    [{ t: "보유 노하우\n(30)", fill: GRAY }, "기획, 운영 경험", one("유리", "월 1.3억 운영 경험"), one("불리", "개발자 신규 채용"), one("불리", "경험 없음"), pt("0 / 30", RED)],
    [{ t: "성공 가능성\n(노하우 제외)", fill: GRAY, colspan: 2 }, { t: "84%\n(77%)", c: BLACK }, { t: "48%\n(68%)", c: RED }, { t: "53%\n(75%)", c: BLACK }, pt("47.5점")],
  ], L, 2.1, CW, [1.55, 1.4, 1.85, 2.35, 1.58, 1.0], { fontSize: 9.5, headSize: 10, rowH: [0.42, 0.39, 0.39, 0.39, 0.39, 0.39, 0.39, 0.42], margin: [1, 3, 1, 3] });
  const oy = 5.4, ow = (CW - 0.2) / 3, oh = 0.86;
  card(s, L, oy, ow, oh, "1안 (권고) : 뼈해장국 + 뼈찜  48%", ["숯과 덕트 조건 없음, 1호 센터 주방 공유", "직화 뼈구이는 월 BEP 전환 뒤 시험 판매"], RED, { size: 9.5, hh: 0.3, hs: 10.5 });
  card(s, L + ow + 0.1, oy, ow, oh, "2안 : 뼈해장국 + 뼈구이  44%", ["특별한 경험은 유리, 그릴과 덕트 필요", "검색 2025년 +11.2%, 2026년 -18.8%"], NAVY, { size: 9.5, hh: 0.3, hs: 10.5 });
  card(s, L + (ow + 0.1) * 2, oy, ow, oh, "1안 매장 손익 (30평대 계산값)", ["월 약 7,900만원 (목표 1.2억의 66%)", "표준 손익 대입 시 영업장이익 약 790만원"], BLUE, { size: 9.5, hh: 0.3, hs: 10.5 });
  foot(s, "유리 만점, 보통 절반, 불리 0점. 성공 가능성(%)은 배점을 합산한 사업부 평가값. 같은 배점의 다른 후보: 닭한마리칼국수 48%, 순대요리 46%, 막국수·수육 36%. 3안(둘 다 판매) 44%");
  banner(s, "1호 : 김치요리 84% 유지 / 2호 후보 : 등뼈요리 48%");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
