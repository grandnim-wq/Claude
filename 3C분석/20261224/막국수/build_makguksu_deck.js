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

// ---------- 사진 자리, 일정 막대 도우미 ----------
const PH_FILL = "EDEDED", PH_LINE = "A6A6A6", PH_TXT = "7F7F7F";

// ---------- 막국수·수육 한식 후보 (2026-12-29 2차 회의, 한식 후보군 비교용 2쪽) ----------
// 원본: 01_막국수_사업성_검토.md / 실행: NODE_PATH=<pptxgenjs node_modules> node build_makguksu_deck.js <out.pptx> <apply_theme.js>
const path = require("path");
const IMG = path.join(__dirname, "..", "images", "hansik_hot");
function img(s, file, x, y, w, h) {
  s.addImage({ path: path.join(IMG, file), x, y, w, h, sizing: { type: "cover", w, h } });
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { type: "none" }, line: { color: BLACK, width: 0.75 } });
}
function cap(s, x, y, w, text, size = 9.5, color = BLACK) {
  s.addText(text, { x, y, w, h: 0.26, fontFace: F, fontSize: size, bold: true, color, align: "center", valign: "middle", margin: 0, isTextBox: true });
}

// 1쪽: 타깃 매장 2곳 (2026-12-26 사용자 지정: 잠실새내 남경막국수, 봉평메밀막국수)
{
  const s = newSlide("1. 막국수·수육: 타깃 매장 2곳",
    "타깃은 사용자 지정(2026-12-26): 잠실새내 남경막국수, 봉평메밀막국수. 근거는 3C분석/20261224/조사/막국수_잠실새내_남경_봉평_조사.md(네이버 플레이스, 공식 홈페이지, 뽈레 2026-12-24 조회). 남경막국수 매장 수는 본부 홈페이지 매장 목록 기준 10곳(속초·주문진 본점, 군포, 가족1~7)으로 적음(2026-12-26 사용자 지시: 조사 기준으로 표기). 남경 잠실점은 네이버 상호 '남경막국수 가족1', 방송은 테이스티로드(2015), 수요미식회(2017), 생방송투데이(2019), 놀라운토요일(2020), 생방송오늘저녁(2022)이고 촬영 매장은 미확인. 봉평메밀막국수는 ㈜메밀나라 '민박사 봉평막국수' 잠실직영점, 소개글에 15년 넘게 한자리. 리뷰는 네이버 방문자 + 블로그·카페 합. 1인 금액은 남경 2인 세트 43,000원 ÷ 2, 봉평 막국수 12,000원 + 수육 반접시 8,000원(계산). 두 매장 모두 라스트오더 20:30이고 면적, 좌석, 매출은 확인 못함. 냉막국수의 메밀 함량 표기는 두 곳 모두 없음. 사진: 남경은 공식 홈페이지, 봉평은 네이버 플레이스 업체 등록 사진.");
  headline(s, "잠실새내 남경막국수와 봉평메밀막국수는 주문 후 뽑는 면에 수육을 더한 1인 2만원대 구성으로 10년 넘게 영업 중이므로, 두 매장을 타깃으로 막국수·수육 브랜드를 제안하고자 함");
  subhead(s, "타깃 매장 2곳의 상품과 운영");
  const cw = (CW - 0.2) / 2, x1 = L, x2 = L + cw + 0.2, y0 = 2.1;
  const col = (x, name, imgs, rows) => {
    headerBox(s, x, y0, cw, 0.32, name, NAVY, 12);
    const iw = (cw - 0.08) / 2;
    img(s, imgs[0], x, y0 + 0.36, iw, 1.22);
    img(s, imgs[1], x + iw + 0.08, y0 + 0.36, iw, 1.22);
    table(s, [["구분", "내용"], ...rows], x, y0 + 1.64, cw, [0.95, cw - 0.95], { fontSize: 9, headSize: 9.5, rowH: 0.27, margin: [1, 3, 1, 3] });
  };
  col(x1, "남경막국수 (잠실새내, 본부 매장 10곳)", ["namgyeong_exterior_official.jpg", "namgyeong_deulkkae_makguksu_official.jpg"], [
    ["형태", "1층 로드샵, 시그니처 중심"],
    ["막국수", { t: "들깨·곤드레 막국수 13,000원", c: RED }],
    ["수육", "막국수 2 + 맛보기 수육 43,000원"],
    ["제면", "주문 뒤 반죽해 뽑는 자가제면"],
    ["겨울 메뉴", "메밀 만두 전골, 온면"],
    ["노출", "리뷰 2,445건, 방송 5회"],
  ]);
  col(x2, "봉평메밀막국수 (잠실새내, 직영점)", ["bongpyeong_noodle_press_naverplace.jpg", "bongpyeong_deulgireum_makguksu_naverplace.jpg"], [
    ["형태", "아파트 상가 지하, 생활 상권 반복 방문"],
    ["막국수", "들기름막국수 12,000원"],
    ["수육", { t: "반접시 8,000원, 한접시 16,000원", c: RED }],
    ["제면", "주문과 동시에 뽑는 국산 메밀면"],
    ["겨울 메뉴", "메밀칼국수, 굴국밥"],
    ["노출", "리뷰 2,325건, 방송 없음"],
  ]);
  const by = 5.66;
  card(s, x1, by, cw, 0.72, "두 매장에서 가져올 것", ["남경의 시그니처 막국수 2종과 겨울 전골", "봉평의 반접시 수육과 1인 구성"], NAVY, { size: 9, hh: 0.26, hs: 10, after: 1 });
  card(s, x2, by, cw, 0.72, "새로 만들 것 : 특이한 한 가지", [{ t: "손님 자리에서 보이는 제면실, 눈앞에서 뽑는 면", b: true, s: 9, c: RED, after: 1 }, { t: "메밀 함량 표기, 저녁에 머무는 공간과 술", b: true, s: 9, after: 1 }], RED, { size: 9, hh: 0.26, hs: 10 });
  banner(s, "남경의 시그니처 + 봉평의 반접시 수육 + 눈앞 제면 = 막국수·수육 제안");
}

// 2쪽: 김치요리(가칭 장안옥)와 비교, 판정
{
  const s = newSlide("2. 막국수·수육: 김치요리와 비교",
    "기준은 2차 보고 덱(50) 6쪽 비교표의 메뉴 아이템 기준에 계절 영향을 더한 것. 근거는 01_막국수_사업성_검토.md 0, 1, 2, 5, 9장. 좋아하는 한식 1위 김치찌개 14%는 한국갤럽(뉴시스 재인용), 상위 10위에 면류 없음. 네이버 검색 증감 수치는 2차 보고 덱에서 사용자가 삭제해 이 장에도 쓰지 않음. 남경 12월 후기는 네이버 방문자 리뷰 1건. 찌개류 섭취 -9.0%는 국밥 리포트 메모(2025-06~2026-05). 막국수 온라인 정보량은 뉴엔AI. 겨울 매출 10~50%는 냉면 전문점 근거 3건(인터뷰 전언, 제분사 안내문, 점주 발언)이고 막국수 수치는 없음. 객단가는 남경 2인 세트 43,000원 ÷ 2 = 21,500원, 봉평 막국수 12,000원 + 반접시 8,000원 = 20,000원(계산). 일 400만원(월 1.2억)에 필요한 회전은 50석 기준 막국수 중심 6.2회전, 수육 포함 4.1회전(점심 3.0 + 저녁 1.1, 수육 주문 비율 점심 30%·저녁 70%와 저녁 인당 28,900원은 낙관 쪽 가정), 김치요리는 4.6회전(통합본 10쪽, 점심 2.4 + 저녁 2.2). 삼산회관 교대점 17평·말죽거리점 16평 월 1.3억은 사용자 확인 값이며 김치요리도 30평대 실적은 없음. 겨울 50%, 봄·가을 75% 가정이면 연평균 1.2억에 성수기 1.6억, 겨울 8,000만원이 필요(계산, 50%는 근거 3건 중 가장 높은 값). 제면 라인 1,500만~2,500만원 추가는 판매업체 글 기준 추정. 시설 투자 2.15억~2.25억, 월 순이익 1,500만원 가정 시 회수 14~15개월(계산). 확인 대상은 타깃 2곳(잠실새내 남경막국수, 봉평메밀막국수). 두 매장은 라스트오더 20:30이라 저녁 술상 매출은 확인되지 않음.");
  headline(s, "1호 권고는 김치요리(가칭 장안옥)이며, 막국수·수육은 화제성과 수요 방향에서 앞서나 겨울 매출과 도심 매장 매출이 확인되지 않았으므로 2호 후보로 두고 확인 뒤 순위를 정해야 함");
  subhead(s, "김치요리(가칭 장안옥)와 같은 기준의 비교");
  const G = (t) => ({ t, c: BLUE });
  table(s, [
    ["기준", "김치요리(가칭 장안옥)", "막국수·수육", "판단"],
    ["구매 주기", "좋아하는 한식 1위 김치찌개(한국갤럽)", "같은 조사 상위 10위에 면류 없음", "김치요리"],
    ["화제성", "솥과 구이 연출", "주문 후 제면, 들깨·곤드레 시그니처, 남경 방송 5회", G("막국수")],
    ["수요 방향", "찌개류 섭취 -9.0%(최근 1년)", "막국수 온라인 정보량 약 48만 → 58만 건(2022 → 2025)", G("막국수")],
    ["계절 영향", "삼산회관 월별 매출 확인 필요", { t: "남경 12월 후기에 대기 없음, 냉면 전문점 겨울 매출은 여름의 10~50%", c: RED }, "김치요리"],
    ["객단가 구조", "점심 15,000원~, 저녁 20,000원~", "막국수 12,000~13,000원, 수육 더해 1인 20,000~21,500원", "수육이 조건"],
    ["유행 수명", "상시 메뉴", "두 매장 10년 넘게 영업, 들기름막국수는 HMR까지 확산", "비슷"],
    ["보유 노하우", "삼산회관 개발·운영 경험", "경험 없음, 제면 경력자 채용 필요", "김치요리"],
    ["노동강도와 확장성", "끓이는 공정, 찌개 베이스 1팩 가능", "제면 담당 1명 추가, 수육 삶고 써는 공정, 면은 1팩 제외", "김치요리"],
  ], L, 2.12, CW, [1.5, 2.9, 4.33, 1.0], { fontSize: 9.5, headSize: 10.5, rowH: 0.33, margin: [2, 4, 2, 4] });
  const oy = 5.2, ow = (CW - 0.2) / 3;
  card(s, L, oy, ow, 1.1, "가안(권고)", ["김치요리 1호, 막국수·수육 2호 후보", "1호 상품군에 여름 메밀면 1종 포함"], RED, { size: 9.5, hh: 0.32 });
  card(s, L + ow + 0.1, oy, ow, 1.1, "나안", ["막국수·수육 1호", "조건: 30평대 연평균 월 1.2억 사례 확인"], NAVY, { size: 9.5, hh: 0.32 });
  card(s, L + (ow + 0.1) * 2, oy, ow, 1.1, "확인할 두 값과 방법", ["두 매장 여름·겨울 월매출: 매출 자료", "좌석, 회전, 수육 주문 비율: 방문 관찰"], BLUE, { size: 9.5, hh: 0.32 });
  s.addText("두 매장의 면적, 좌석, 매출은 공개된 값 없음. 겨울 50%, 봄·가을 75% 가정이면 연평균 월 1.2억에 성수기 1.6억이 필요(계산). 김치요리도 30평대 실적은 없음", { x: L, y: 6.31, w: CW, h: 0.18, fontFace: F, fontSize: 7.5, bold: true, color: MID, align: "center", valign: "middle", margin: 0, isTextBox: true });
  banner(s, "1호 김치요리 진행 → 막국수·수육 매출 2개 값 확인 → 2호 순위 확정");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
