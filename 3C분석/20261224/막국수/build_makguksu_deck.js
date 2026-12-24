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

// 1쪽: 잘되는 브랜드와 제안
{
  const s = newSlide("1. 한식 2호 후보: 막국수·수육",
    "2차 보고 덱(50) 4~6쪽 ② 막국수·수육의 상세 장. 근거는 01_막국수_사업성_검토.md 3, 4, 7장과 조사 B. 고기리막국수 연매출 40억은 한국경제 2025-04-02 보도(https://www.hankyung.com/article/2025040264381), 하루 1,000명 이상은 경기도 소식지 181호. 메밀단편 1곳(2024-02) → 4곳(2026-12)은 연합뉴스 2026-12-09, 여의도점 하루 200여 명은 뉴데일리 2024-03-21. 가격과 방문자 리뷰 수는 네이버 플레이스 2026-12-24 열람 값(2차 보고 덱의 리뷰 수는 방문자 + 블로그 합이라 기준이 다름), 청류벽 가격은 시점 미표시. 표의 4곳 가운데 주문 후 제면이 조사로 확인된 곳은 고기리막국수이고 4곳 공통은 수육류 판매임. 2차 보고 덱의 참고 매장 남경막국수, 봉평메밀막국수는 그 덱 4쪽에 있어 여기서는 매출·확장 사례 중심으로 실음. 상품 구성은 2차 보고 덱 5쪽과 같은 값(막국수 12,000~13,000원, 수육 반접시 8,000원~). 기본 면을 순메밀로 할지 메밀 70~80% 배합으로 할지는 미정. 사진: 제면은 고기리막국수(경기도 소식지), 수육은 봉평메밀막국수(네이버 플레이스).");
  headline(s, "막국수는 고기리막국수(연매출 40억), 메밀단편(직영 4곳)처럼 대기가 생기는 매장이 있고 조사한 4곳 모두 수육을 함께 팔므로, 눈앞에서 뽑는 메밀면과 수육을 2호 후보로 제안하고자 함");
  subhead(s, "잘되는 막국수 브랜드와 제안 구성");
  const px = L, pw = 3.05;
  img(s, "makguksu_gogiri_gg_3.jpg", px, 2.14, pw, 1.78);
  cap(s, px, 3.93, pw, "주문 후 뽑는 메밀면 (사진 고기리막국수)", 9);
  img(s, "bongpyeong_suyuk_naverplace.jpg", px, 4.24, pw, 1.78);
  cap(s, px, 6.03, pw, "수육 한 접시 (사진 봉평메밀막국수)", 9);
  const tx = px + pw + 0.2, tw = CW - pw - 0.2;
  table(s, [
    ["브랜드", "형태", "대표 메뉴와 가격", "확인된 지표"],
    ["고기리막국수\n(용인)", "직영 1곳", "들기름막국수 12,000원\n수육 소 18,000원", { t: "연매출 40억(2025 보도)\n하루 1,000명 이상", c: RED }],
    ["메밀단편\n(여의도 외)", "교촌에프앤비\n직영 4곳", "들기름 메밀면 14,000원\n한우 수육 28,000원", "2024년 1곳 → 2026년 4곳\n여의도점 하루 200여 명"],
    ["성천막국수\n(답십리, 논현)", "가족 운영 2곳", "물·비빔 9,000원\n막국수 + 제육 1인 11,000원", "주말 웨이팅\n방문자 리뷰 2곳 합 2,863건"],
    ["청류벽\n(강남역)", "1곳", "막국수 12,000원\n제복쟁반 88,000원", "줄서는식당 방송(2022)\n방문자 리뷰 1,507건"],
  ], tx, 2.14, tw, [1.3, 1.1, 2.03, 2.05], { fontSize: 9.5, headSize: 10, rowH: [0.3, 0.52, 0.52, 0.52, 0.52], margin: [2, 3, 2, 3] });
  const cy = 4.62, cw3 = (tw - 0.2) / 3;
  card(s, tx, cy, cw3, 1.67, "특이한 한 가지", [
    { t: "눈앞에서 뽑는 면", s: 11, c: RED, after: 4 },
    { t: "입구 통유리 제면실에서", s: 9.5, after: 2 },
    { t: "주문마다 면을 뽑는 장면", s: 9.5 },
  ], NAVY, { size: 9.5 });
  card(s, tx + cw3 + 0.1, cy, cw3, 1.67, "상품 구성(가안)", [
    "막국수 12,000~13,000원",
    "수육 반접시 8,000원~",
    "순메밀 100% 하루 한정",
  ], NAVY, { size: 9.5 });
  card(s, tx + (cw3 + 0.1) * 2, cy, cw3, 1.67, "남은 과제", [
    { t: "겨울 매출, 도심 매출 미확인", b: true, s: 9.5, c: RED, after: 3 },
    { t: "제면 인력과 제면실 면적", b: true, s: 9.5, after: 3 },
    { t: "메밀단편이 먼저 간 방향", b: true, s: 9.5, after: 3 },
  ], NAVY, { size: 9.5 });
  s.addText("가격·방문자 리뷰는 네이버 플레이스 2026-12-24 열람, 청류벽 가격은 시점 미표시. 도심 매장 매출은 공개된 값 없음", { x: L, y: 6.3, w: CW, h: 0.18, fontFace: F, fontSize: 7.5, bold: true, color: MID, align: "center", valign: "middle", margin: 0, isTextBox: true });
  banner(s, "눈앞에서 뽑는 메밀면 + 수육 반접시 = 한식 2호 후보 제안");
}

// 2쪽: 김치요리(가칭 장안옥)와 비교, 판정
{
  const s = newSlide("2. 막국수·수육: 김치요리와 비교",
    "기준은 2차 보고 덱(50) 6쪽 비교표의 메뉴 아이템 기준에 계절 영향을 더한 것. 근거는 01_막국수_사업성_검토.md 0, 1, 2, 5, 9장. 좋아하는 한식 1위 김치찌개 14%는 한국갤럽(뉴시스 재인용), 상위 10위에 면류 없음. 검색 증감(김치찌개 -23.6%, 막국수 -7.5%)과 여름 검색이 겨울의 약 3배는 2차 보고 덱 6쪽의 네이버 데이터랩 상대 지수. 찌개류 섭취 -9.0%는 국밥 리포트 메모(2025-06~2026-05). 막국수 온라인 정보량은 뉴엔AI. 겨울 매출 10~50%는 냉면 전문점 근거 3건(인터뷰 전언, 제분사 안내문, 점주 발언)이고 막국수 수치는 없음. 객단가는 네이버 플레이스 2026-12-24 가격으로 2인 기준 계산. 일 400만원(월 1.2억)에 필요한 회전은 50석 기준 막국수 중심 6.2회전, 수육 포함 4.1회전(점심 3.0 + 저녁 1.1, 수육 주문 비율 점심 30%·저녁 70%와 저녁 인당 28,900원은 낙관 쪽 가정), 김치요리는 4.6회전(통합본 10쪽, 점심 2.4 + 저녁 2.2). 삼산회관 교대점 17평·말죽거리점 16평 월 1.3억은 사용자 확인 값이며 김치요리도 30평대 실적은 없음. 겨울 50%, 봄·가을 75% 가정이면 연평균 1.2억에 성수기 1.6억, 겨울 8,000만원이 필요(계산, 50%는 근거 3건 중 가장 높은 값). 제면 라인 1,500만~2,500만원 추가는 판매업체 글 기준 추정. 시설 투자 2.15억~2.25억, 월 순이익 1,500만원 가정 시 회수 14~15개월(계산). 실사 후보: 메밀단편 여의도점, 청류벽, 성천막국수 논현점, 남경막국수, 봉평메밀막국수.");
  headline(s, "1호 권고는 김치요리(가칭 장안옥)이며, 막국수·수육은 화제성과 수요 방향에서 앞서나 겨울 매출과 도심 매장 매출이 확인되지 않았으므로 2호 후보로 두고 확인 뒤 순위를 정해야 함");
  subhead(s, "김치요리(가칭 장안옥)와 같은 기준의 비교");
  const G = (t) => ({ t, c: BLUE });
  table(s, [
    ["기준", "김치요리(가칭 장안옥)", "막국수·수육", "판단"],
    ["구매 주기", "좋아하는 한식 1위 김치찌개(한국갤럽)", "같은 조사 상위 10위에 면류 없음", "김치요리"],
    ["화제성", "솥과 구이 연출", "눈앞 제면, 한정 수량, 대기 사례", G("막국수")],
    ["수요 방향", "김치찌개 검색 -23.6%, 찌개류 섭취 -9.0%", "막국수 검색 -7.5%, 온라인 정보량 48만 → 58만 건", G("막국수")],
    ["계절 영향", "삼산회관 월별 매출 확인 필요", { t: "여름 검색이 겨울의 약 3배, 냉면 전문점 겨울 매출은 여름의 10~50%", c: RED }, "김치요리"],
    ["객단가 구조", "점심 15,000원~, 저녁 20,000원~", "막국수만 9,000~16,000원, 수육 포함 15,500~28,000원", "수육이 조건"],
    ["유행 수명", "상시 메뉴", "성천막국수 1966년 개업, 들기름막국수는 HMR까지 확산", "비슷"],
    ["보유 노하우", "삼산회관 개발·운영 경험", "경험 없음, 제면 경력자 채용 필요", "김치요리"],
    ["노동강도와 확장성", "끓이는 공정, 찌개 베이스 1팩 가능", "제면 담당 1명 추가, 수육 삶고 써는 공정, 면은 1팩 제외", "김치요리"],
  ], L, 2.12, CW, [1.5, 2.9, 4.33, 1.0], { fontSize: 9.5, headSize: 10.5, rowH: 0.33, margin: [2, 4, 2, 4] });
  const oy = 5.2, ow = (CW - 0.2) / 3;
  card(s, L, oy, ow, 1.1, "가안(권고)", ["김치요리 1호, 막국수·수육 2호 후보", "1호 상품군에 여름 메밀면 1종 포함"], RED, { size: 9.5, hh: 0.32 });
  card(s, L + ow + 0.1, oy, ow, 1.1, "나안", ["막국수·수육 1호", "조건: 30평대 연평균 월 1.2억 사례 확인"], NAVY, { size: 9.5, hh: 0.32 });
  card(s, L + (ow + 0.1) * 2, oy, ow, 1.1, "확인할 두 값과 방법", ["도심 매장 여름·겨울 월매출: 매출 자료", "좌석, 회전, 수육 주문 비율: 1월 방문 관찰"], BLUE, { size: 9.5, hh: 0.32 });
  s.addText("검색 증감은 네이버 데이터랩 상대 지수(2차 보고 6쪽). 겨울 50%, 봄·가을 75% 가정이면 연평균 월 1.2억에 성수기 1.6억이 필요(계산). 김치요리도 30평대 실적은 없음", { x: L, y: 6.31, w: CW, h: 0.18, fontFace: F, fontSize: 7.5, bold: true, color: MID, align: "center", valign: "middle", margin: 0, isTextBox: true });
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
