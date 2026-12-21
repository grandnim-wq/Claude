// 아모제 퓨처랩 신규 브랜드 사업계획 (회장 브리핑, 2026-12-23) 생성 스크립트
// 본문은 도표·사진 위주, 부록은 표와 상세. 브랜드별 본문 3장: 콘셉트와 시장 근거, 매장 이미지, 메뉴. 회색 점선 상자는 사진 자리
// v3 원칙: 상위 전략(배경, 미션, 역할, 포트폴리오) 먼저, 3단계 검증, 표준 모델과 손익 양식, 쉬운 보고서 문장(writing-craft rules-ko.md 8장)
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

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
const IMG_DIR = require("path").join(__dirname, "..", "20261217", "images");
function photo(s, x, y, w, h, label, desc) {
  // label이 { img, cap } 이면 실제 사진을 넣고 아래에 출처 띠를 붙임
  if (label && typeof label === "object") {
    s.addImage({ path: require("path").join(IMG_DIR, label.img), x, y, w, h, sizing: { type: "cover", w, h }, objectName: "photo" });
    // 출처 띠는 화면에 넣지 않음 (2026-12-17 사용자 지시). 출처는 images/web/sources.md
    return;
  }
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: PH_FILL }, line: { color: PH_LINE, width: 1, dashType: "dash" }, objectName: "photo_slot" });
  const t = [
    { text: "[사진] " + label, options: { fontSize: 11.5, bold: true, color: "404040", breakLine: !!desc } },
  ];
  if (desc) t.push({ text: desc, options: { fontSize: 9, bold: true, color: PH_TXT } });
  s.addText(t, { x, y, w, h, fontFace: F, align: "center", valign: "middle", margin: 6, isTextBox: true, paraSpaceAfter: 4 });
}
function caption(s, x, y, w, text, color = BLACK, size = 10) {
  s.addText(text, { x, y, w, h: 0.3, fontFace: F, fontSize: size, bold: true, color, align: "center", valign: "middle", margin: 0, isTextBox: true });
}

// 브랜드 3장 공통 표: 2열(항목, 내용)
function infoTable(s, rows, x, y, w, rowH, fs = 10) {
  table(s, [["구분", "내용"], ...rows], x, y, w, [1.25, w - 1.25], { fontSize: fs, headSize: fs + 0.5, rowH });
}

// ---------- 5-1. 창희옥 ----------
const B1 = {
  title: "5. 1차 브랜드 ① 창희옥",
  n1: "브랜드명 창희옥은 사용자 확정(2026-12-17). 엑셀의 '자문밖' 접두어는 자문밖 브랜드 체계와 연결할지 확인 전이라 뺌. 상권: 안국·북촌·성수 핫플레이스 + 오피스 복합상권(2026-12-17 사용자 확정, 자문밖 브랜드 상표·가맹 분석 세션 논의 내용, 2026-12-16 '오피스 상권'을 대체). 근거: 리뷰 인용은 경쟁 매장 리뷰 126건 중 1건(3C 고객 분석), 3.3㎡당 연매출과 이탈률은 공정위 정보공개서 요약 공시(2025 실적, 한식2 포맷 비교 2026-12-16), 가맹점 감소 수치도 같은 출처. 참고 브랜드와 경쟁 브랜드는 엑셀 원문.",
  h1: "백채김치찌개 188개 등 김치찌개 전문 브랜드가 매장형으로 자리 잡았으므로, 창희옥은 점심 1인 돼지김치찌개와 저녁 구이를 함께 파는 로드샵으로 열어야 함",
  info: [
    ["콘셉트", "돼지김치찌개, 돼지김치구이 전문점"],
    ["출점 형태", "로드샵 직영 → 백화점 → 컨세션 1인 메뉴"],
    ["1호점 상권", { t: "[오피스 또는 안국·북촌·성수] 확정 필요", c: RED }],
    ["주 고객", "30~50대 직장인, 핫플레이스 방문객"],
    ["TPO", "점심 1인 식사, 저녁 식사 겸 반주"],
    ["객단가", "13,000원 (찌개 1인 1만원~, 구이 2인 3만원~)"],
    ["참고 브랜드", "삼산회관, 고씨네고추장찌개"],
    ["경쟁 브랜드", "백채김치찌개, 정통집, 군산오징어, 해탄"],
  ],
  hero: ["끓고 있는 돼지김치찌개와 돼지김치구이 한 상", "브랜드 첫인상을 보여 줄 대표 장면 1컷"],
  why: [
    "김치찌개 경쟁 매장 리뷰 126건 중 \"김치찌개만 먹으러 가도 인정\" 반응",
    "김치찌개 매장형 시장 유지: 백채 188개, 강순자 61개, 배부장 65개 (2025 공시)",
    "오징어 불고기 해탄은 2022년 1호점 뒤 3년에 60개 (2025 공시)",
    "퓨처랩 개발 경험으로 개발 기간 3개월",
  ],
  b1: "1인 돼지김치찌개 중심 로드샵으로 3~4월 오픈",
  n2: "면적은 사용자 확인(2026-12-18): 한식은 플래그십 스토어(파일럿샵) 30~40평대, 모델샵 20평대. 양식은 플래그십 40~50평대, 모델샵 20~30평대. 소형 15~17평 유닛은 2028 컨세션 단품 설계에 씀(성장 브랜드 실면적 추정치). 김치찌개 매장 구조는 카카오맵 원문 확인 6곳(2026-12-15). 인테리어 방향은 제안이며 디자인 외주와 1월 확정.",
  h2: "점심 1인 찌개와 저녁 구이는 조리 속도와 화구가 다르므로, 창희옥 1호점은 30~40평대 랜드마크 매장에 찌개 화구와 구이 화구를 나눠 설계해야 함",
  photos: [
    ["매장 외관", "멀리서도 김치찌개 집으로 읽히는 간판", "방향(제안): 노포형 간판, 큰 메뉴명"],
    ["내부 좌석", "1인석, 2인석 중심, 저녁 4인 배치", "방향(제안): 스테인리스 테이블, 돌판"],
    ["주방과 구이", "미리 끓여 두는 찌개 화구와 구이 화구", "방향(제안): 김치 숙성 공간 노출"],
  ],
  store: [
    ["면적", "플래그십 30~40평대, 모델샵 20평대"],
    ["좌석", "1인석·2인석 중심"],
    ["주방", "찌개 화구 + 구이 화구, 김치 숙성 공간"],
    ["영업", "점심 회전 + 저녁 반주, 주말 영업은 오픈 3개월 안에 결정"],
    ["투자비", "5억 목표 (보증금 1.5억 포함)"],
  ],
  storeWhy: [
    "오피스 김치찌개 맛집 6곳은 메뉴 1~3종, 점심 찌개와 저녁 1종 구조",
    "찌개를 미리 끓여 두는 매장은 점심 제공 시간이 짧음",
    "핫플레이스·오피스 임대료가 높아 3.3㎡당 연매출 목표를 [ ]만원 이상으로 설정",
  ],
  b2: "점심 찌개 회전과 저녁 구이 객단가를 한 매장에서",
  n3: "메뉴는 엑셀 원문. 단 엑셀의 '오징어 돼지 부대 모듬구이'는 돼지오징어 김치볶음으로 바꾸고 부대는 사리로 넣음(오징어·쭈꾸미 시장 조사 2026-12-17: 돼지+오징어+김치 조합은 오삼두루치기 계열로 이미 있어 이름과 1인 판매 형식으로 차별, 해탄 1인 14,000원·개미집 낙곱새 1인 12,000원, 쭈꾸미는 국산 생산 2020년 4,306t → 2024년 2,361t이라 상시 메뉴에서 제외, 냉동 오징어 소비자가 kg 2021년 15,260원 → 2025년 20,108원). 메뉴 상한은 한식2 포맷 비교의 설계 가설(1인 식사 3종 + 안주 2종). 가격은 사용자 안(찌개 1인 1만원~, 구이 2인 3만원~, 2026-12-17). 성장 브랜드 실판매가 9,000~10,500원보다 높아 2호점 이후 가격 기준은 1월에 정함. 일정은 사업전개 전략안 v10(1월 시제품 확정은 사업부장 주관, 2월 점포 계약과 인력 채용, 3월 오픈, 6월 중간 판정, 9월 확정 판정).",
  h3: "점심 1인 찌개, 저녁 2인 구이로 매출이 나뉘므로, 창희옥은 찌개 1만원, 구이 2인 3만원부터로 메뉴판을 짜고 1월 시제품, 2월 계약, 3~4월 오픈으로 준비해야 함",
  menus: [
    ["돼지 김치찌개", "대표 메뉴, 1인 뚝배기", "돼지 김치찌개 (대표) 10,000원~"],
    ["돼지김치구이", "구이, 2인부터", "돼지김치구이 2인 30,000원~"],
    ["오징어 불고기", "구이, 2인부터", "오징어 불고기 [ ]원"],
    ["돼지오징어 김치볶음", "시그니처, 점심 1인 철판", "돼지오징어 김치볶음 1인 13,000원 (제안)"],
  ],
  menuTable: [
    ["대표", { t: "1인 돼지 김치찌개 (10,000원~)", c: RED }],
    ["식사", "부대 김치찌개, 돼지오징어 김치볶음 1인 철판 (13,000원 제안)"],
    ["구이 (2인~)", "돼지김치구이(30,000원~), 오징어 불고기, 돼지오징어 김치볶음(부대 사리 선택)"],
    ["한정", "쭈꾸미 김치볶음 (3~5월 제철 한정, 판매량 보고 상시화)"],
    ["사이드", "김치말이국수, 김치 돈까스, 계란말이, 오징어 튀김"],
    ["객단가", "13,000원 (찌개 1인 1만원~, 구이 2인 3만원~ 기준)"],
  ],
  launch: [
    ["1월", "시제품 확정(사업부장), 상권 확정, 점포 탐색"],
    ["2월", "점포 계약, 점장·주방 책임자 채용"],
    [{ t: "3~4월", c: RED }, { t: "1호점 오픈", c: RED }],
    ["오픈 3개월", "중간 판정 (대표 메뉴 비중, 재방문율)"],
    ["오픈 6개월", "확정 판정 → 유닛 표준화, 백화점 입점"],
  ],
  b3: "1월 시제품 확정, 3~4월 오픈",
};

// ---------- 5-2. 퓨전양식 ----------
const B2 = {
  title: "5. 1차 브랜드 ② 퓨전양식",
  n1: "엑셀 E열(퓨전양식 레스토랑)과 G열(피자&파스타)을 합친 안(2026-12-17 사용자 결정). 2026-12-18 사용자 결정: 함박은 퓨전일식으로 옮기고 스테이크는 양식에 둠. 진입가 메뉴를 소고기 대신 함박, 목살 스테이크로 두는 것은 사용자 결정(2026-12-17, 소고기 원가 부담). 브랜드명 미정. 근거는 가성비 패밀리레스토랑 4개국 분석(2026-12): 27개 브랜드 중 성장기 3개(애슐리퀸즈, 코지하우스, 감동의 고기와 쌀), 코지하우스 10달러 스테이크 13,900원(카카오맵 실측), 척아이롤 100g 4,343원 평년 대비 +40.5%(2026-06 보도). 빗쿠리동키 메뉴는 공식 메뉴 수집(2026-12-15). 디트로이트 피자 근거는 피자 시장 조사(2026-12-17). 피자 시장 조사(2026-12-17): 피자 프랜차이즈 시장 2017년 2조원 → 2022년 1.2조원(유로모니터, 이코노미스트 2024-01), 피자몰 조각 매장 2022년 3개 → 2026-10 25개(원문 확인), 국내 디트로이트 전문점 2~3인 한 판 15,800~31,900원(모터 시티 24,900~31,900원), Emmy Squared(미국 디트로이트 피자 + 버거) 2023년 24개점, 시스템 매출 6,500만달러. 1인 팬 9,900원 시작가는 판단(제안).",
  h1: "국내 디트로이트 피자 전문점은 2~3인 한 판 2만원대이고 피자몰 조각 매장은 3개에서 25개로 늘었으므로, 퓨전양식은 1인 팬 피자와 목살 스테이크를 1만원 안팎에 팔아야 함",
  info: [
    ["콘셉트", "1인 디트로이트 팬 피자, 파스타, 스테이크 캐주얼 레스토랑"],
    ["진입가 메뉴", { t: "1인 팬 피자, 목살 스테이크 9,900원~ (제안)", c: RED }],
    ["출점 형태", "로드샵 직영 → 백화점 → 컨세션"],
    ["1호점 상권", "주거, 대학가, 외곽"],
    ["주 고객, TPO", "평일 20~30대 1~2인, 주말 가족"],
    ["객단가", "11,000원"],
    ["참고 브랜드", "코지하우스, 피자덕후, MAMA'S TOO, Emmy Squared(미국)"],
    ["경쟁 브랜드", "사이제리아, 코지하우스, PAZZI(호주)"],
  ],
  hero: ["1인 팬 피자와 목살 스테이크 한 상", "혼자 와도 한 상, 둘이면 세트 1컷"],
  why: [
    "4개국 27개 브랜드 중 성장기 3개, 그중 2개가 한국 중저가 양식",
    "한국 브랜드는 소고기 스테이크 13,900원대 미끼, 척아이롤 가격은 평년 대비 +40.5%",
    "국내 디트로이트 전문점은 2~3인 한 판 15,800~31,900원, 1인 메뉴가 비어 있음",
    "피자 수요는 1인·조각으로 이동: 피자몰 조각 매장 3개 → 25개 (2022 → 2026)",
  ],
  b1: "목살 스테이크 진입가와 1인 디트로이트 피자로 차별화",
  n2: "코지하우스 월매출 8,456만원, 평당 105만원은 공정위 정보공개서 집계 사이트 값(4개국 분석 인용). 호주 사례(호그스브레스 83점 → 15점)와 사이제리아 원가율 48.3%(유가증권보고서)도 같은 분석. 면적은 중대형이나 수치는 미정이라 [ ].",
  h2: "호주 호그스브레스는 매장 조리 18시간과 주말 인건비 부담 속에 83점에서 15점으로 줄었으므로, 퓨전양식은 오븐, 그릴 마감만 매장에 두고 반조리 공급처를 확보해야 함",
  photos: [
    ["매장 외관", "평일 1~2인, 주말 가족이 들어오기 쉬운 외관", "방향(제안): 밝은 조명, 큰 창"],
    ["내부 좌석", "2인 테이블 중심, 4인 부스 일부", "방향(제안): 평일 1~2인, 주말 가족"],
    ["오픈 키친", "피자 오븐과 그릴, 철판 서빙", "방향(제안): 오븐을 입구 쪽에 노출"],
  ],
  store: [
    ["면적", "플래그십 40~50평대, 모델샵 20~30평대"],
    ["좌석", "2인 테이블 중심, 4인 부스 일부"],
    ["주방", "피자 오븐(한 판 12~15분, 반쯤 구운 팬 운영) + 그릴"],
    ["공급", "도우, 소스 OEM 반조리 검토"],
    ["투자비", "5억 목표 (보증금 1.5억 포함)"],
  ],
  storeWhy: [
    "코지하우스 월매출 8,456만원, 평당 105만원 (정보공개서 집계)",
    "호주는 매장 조리 공정이 긴 체인이 줄고 중앙주방 체인이 남음",
    "사이제리아 원가율 48.3%, 초저가 광폭 메뉴는 피함",
  ],
  b2: "오븐, 그릴 동선 중심 설계와 OEM 반조리 공급",
  n3: "메뉴는 엑셀 원문(사이드의 파스타, 디트로이트 피자 중복은 메인으로 정리). 사이드 콘수프, 시저 샐러드는 보완 제안. 빗쿠리동키 레귤러 함박 디시 S 970엔, M 1,190엔, L 1,530엔(2026-12-15 공식 메뉴, 100엔 = 822.22원 환산 7,976원, 9,784원, 12,580원). 오픈 5~6월은 사용자 확정(2026-12-17).",
  h3: "국내 디트로이트 전문점은 2~3인 한 판이 2만원대라 혼자서는 주문하기 어려우므로, 퓨전양식은 1인 팬 피자와 목살 스테이크 진입가를 고정하고 토핑과 세트로 11,000원을 맞춰야 함",
  menus: [
    ["1인 디트로이트 팬 피자", "대표 메뉴, 사각 팬 1인분", "1인 팬 피자 (대표) 9,900원~"],
    ["디트로이트 피자 (2~3인)", "주말 가족, 한 판 공유", "디트로이트 피자 한 판"],
    ["큐브 목살 스테이크", "진입가 메뉴, 소고기 대신 목살", "큐브 목살 스테이크 [ ]원"],
    ["파스타", "펜네, 리가토니", "파스타 [ ]원"],
  ],
  menuTable: [
    ["대표", { t: "1인 디트로이트 팬 피자 (조각 포장 병행)", c: RED }],
    ["진입가", "큐브 목살 스테이크"],
    ["파스타", "펜네, 리가토니"],
    ["사이드", "콘수프, 시저 샐러드 (보완 제안)"],
    ["객단가 올리기", "사이즈업, 토핑 추가, 피자·음료 세트"],
  ],
  launch: [
    ["1월", "대표 메뉴 시제품, 상권 조사"],
    ["2월", "메뉴 확정, 점포 탐색"],
    ["3~4월", "도우·패티 OEM 협의, 점포 계약, 인력 채용"],
    [{ t: "5~6월", c: RED }, { t: "1호점 오픈", c: RED }],
    ["오픈 후", "3개월 중간 판정, 6개월 확정 판정"],
  ],
  b3: "진입가 고정, 5~6월 오픈",
};

// ---------- 5-3. 퓨전일식 ----------
const DB = "참고: DEARBROS 오사카 센니치마에점 (현장 사진)";
const B3 = {
  title: "5. 1차 브랜드 ③ 퓨전일식",
  n1: "브랜드명 미정(사업전개 전략안 v10에서는 '오므토' 가칭). 콘셉트는 사용자 확정(2026-12-17): 디어브로스처럼 즉석으로 만드는 오믈렛 + 일본식 철판볶음 카레, 스프 카레. 사진은 사용자가 2026-11 현장에서 찍은 DEARBROS 센니치마에점 사진(3개 브랜드 개선전략 v7 11쪽). 메뉴 8종, 사이즈 5단계, 580~3,680엔은 같은 현장 기록. 타베로그 3.38/134건은 원문 확인(3C 고객 분석). 오므토토마토 운영 이력은 자사 분석(1996년 운영 시작, 2010년 가맹 진출 보도). 카레·오믈렛 시장 조사(2026-12-17): CoCo이찌방야 한국 39개(2025-07, 직영 13, 가맹 26, 인사이트 2025-08-08), 아비꼬 운영사 매출 2022년 256억원 → 2025년 284억원(잡코리아 NICE), CoCo 기본오무카레 10,000원, 브릭커리 퐁듀치즈함박에그카레 14,900원, 서울 스프카레 13,000~15,000원(polle 메뉴), 국내 철판·야키카레 전문점은 검색으로 찾지 못함. 메뉴 가격은 판단(제안).",
  h1: "디어브로스는 손님 앞에서 즉석으로 만드는 오믈렛과 사이즈 5단계로 줄을 세우므로, 퓨전일식은 즉석 몬스터 오믈렛에 일본식 카레와 철판 함박을 더한 전문점으로 열어야 함",
  info: [
    ["콘셉트", "즉석 몬스터 오믈렛, 일본식 카레 3종, 철판 함박"],
    ["출점 형태", "로드샵 직영 → 컨세션, 백화점"],
    ["1호점 상권", { t: "[목적형 상권 또는 오피스] 확정 필요", c: RED }],
    ["주 고객", "20~30대 직장인, 커플"],
    ["TPO", "점심 혼밥, 저녁 데이트 한 접시"],
    ["객단가", "14,000원"],
    ["참고 브랜드", "디어브로스, 빗쿠리동키 (일본)"],
    ["경쟁 브랜드", "아비꼬, 브릭커리, CoCo이찌방야, 이쿠라(더현대 서울)"],
  ],
  hero: [{ img: "db_dish.jpg", cap: DB }],
  why: [
    "디어브로스 센니치마에점 타베로그 3.38, 리뷰 134건, 매장 앞 대기 줄",
    "디어브로스 메뉴 8종에 사이즈 5단계(S~JOKER), 580~3,680엔",
    "빗쿠리동키는 메인 41종 중 37종이 함박, 일본 349점",
    "국내 일본식 카레 체인 CoCo 39개, 아비꼬 100개 안팎 18년째 운영, 철판볶음 카레 전문점은 아직 없음",
  ],
  b1: "즉석 오믈렛, 일본식 카레 3종, 철판 함박으로 출발",
  n2: "사진 3장은 사용자 현장 사진(DEARBROS 센니치마에점 외관과 대기 줄, 오픈 주방, 메뉴판). 국내 오므라이스 전문점의 '갈라 주기' 연출은 다락, 양송이식당, 낙원테산도, 후라토식당에서 확인(한국 벤치마킹 2026-11-24). 조리 설비와 배기 조건은 자사 분석.",
  h2: "오믈렛 즉석 조리는 손님이 사진을 남기는 장면이면서 숙련 인력에 기대는 공정이므로, 퓨전일식 매장은 바 좌석 앞에 조리 주방을 두고 카레와 소스는 반조리로 받아야 함",
  photos: [
    [{ img: "db_front.jpg", cap: DB }, "", "방향: 큰 메뉴 사진 간판, 대기 동선"],
    [{ img: "db_kitchen.jpg", cap: DB }, "", "방향: 불 앞 조리를 손님에게 노출"],
    [{ img: "db_menu.jpg", cap: DB }, "", "방향: 사진 메뉴판, 사이즈 표기"],
  ],
  store: [
    ["면적", "플래그십 30~40평대 (한식 기준 가정, 1월 확정)"],
    ["좌석", "조리 바 좌석 + 2인석 중심"],
    ["주방", "오믈렛 팬, 철판 카레, 튀김기 (배기 확인)"],
    ["공급", "카레 루, 스프 카레 육수, 함박 패티, 소스 OEM 반조리 검토"],
    ["투자비", "5억 목표 (보증금 1.5억 포함)"],
  ],
  storeWhy: [
    "오믈렛 즉석 조리는 숙련 의존, 다점포 품질 재현이 과제",
    "오믈렛 + 카레(CoCo, 브릭커리), 눈앞 철판 오믈렛(이쿠라)은 이미 있음 → 철판볶음 카레와 사이즈로 구분",
    "조리 시간대 주문 비중, 외국인 결제 비중으로 고객 확인",
  ],
  b2: "조리 바 좌석과 반조리 소스로 숙련 부담 축소",
  n3: "메뉴는 엑셀 원문. 메뉴 형식 5종 × 단백질 4종(소, 돼지, 닭, 새우)이면 20종이 되어 오픈 메뉴 축소를 제안. 사이즈 단계와 고객별 인기 라벨은 사용자 현장 메모(가져올 것은 사이즈 체계와 라벨, 달걀 형태는 다르게). 오픈 8~9월은 사용자 확정(2026-12-17). 메뉴 형식 5종 × 단백질 4종 = 20종이라 오픈 메뉴 축소.",
  h3: "손님 앞에서 완성하는 몬스터 오믈렛 카레를 대표로, 철판 함박을 진입 메뉴로 두고, 카레 3종과 사이즈 단계로 고르게 해 8~9월 오픈을 준비해야 함",
  menus: [
    ["몬스터 오믈렛", "대표 메뉴, 카레 조합", "몬스터 오믈렛 카레 (대표) 14,900원~"],
    ["철판 함박스테이크", "진입가 메뉴, 빗쿠리동키 참고", "철판 함박스테이크 9,900원~"],
    ["철판볶음 카레", "철판 서빙", "철판볶음 카레 13,900원~"],
    ["스프 카레", "삿포로식, 저녁 메뉴", "스프 카레 14,900원~"],
  ],
  menuTable: [
    ["대표", { t: "몬스터 오믈렛 카레", c: RED }],
    ["카레", "카레라이스, 철판볶음 카레, 스프 카레"],
    ["사이즈", "5단계, 인기 라벨 (디어브로스 참고), 단백질 토핑은 오픈 2종"],
    ["가격", "대표 14,900원 (제안, 브릭커리 14,900원과 같은 선)"],
    ["진입가", "철판 함박스테이크, 카레라이스 9,900원~ (제안)"],
    ["사이드", "가라아게, 교자, 일본식 돈카츠"],
  ],
  launch: [
    ["1~2월", "콘셉트 기획, 브랜드명 결정"],
    ["3~5월", "오믈렛·카레 시제품, 상권 결정"],
    ["6~7월", "점포 계약, 조리 인력 교육, 소스 OEM"],
    [{ t: "8~9월", c: RED }, { t: "1호점 오픈", c: RED }],
    ["오픈 후", "3개월 중간 판정, 6개월 확정 판정"],
  ],
  b3: "대표 메뉴 1종과 사이즈 단계로 8~9월 오픈",
};

// ---------- 브랜드 본문용 추가 값 (상권, 대표 메뉴 판단 포함) ----------
Object.assign(B1, {
  title: "4. 1차 브랜드 ① 창희옥", name: "창희옥", cat: "한식  |  로드샵  |  안국·북촌·성수 복합상권",
  slogan: "점심엔 김치찌개 한 그릇, 저녁엔 김치구이 한 판", kpiMenu: "1인 돼지김치찌개",
  story: "세계관 (제안): 자문밖을 나서면 만나는 김치찌개 집, 창희옥",
  kpi: [["객단가", "13,000원"], ["오픈", "2027년 3~4월"], ["대표 메뉴", "찌개 1만원~"]],
  thumb: ["대표 메뉴 사진", ""],
  chart: { title: "김치찌개·오징어 전문 브랜드 매장 수 (2025년 말, 개)", labels: ["백채김치찌개", "배부장찌개", "강순자김치찌개", "해탄 (오징어)", "군산오징어"], values: [188, 65, 61, 60, 13], src: "출처: 공정위 가맹사업 정보공개서 요약 공시 (2025 실적)" },
  storeKey: "30~40평대 랜드마크 매장   |   1인석·2인석 중심   |   찌개 화구와 구이 화구 분리   |   매장 김치 숙성",
  flow: [["점심", "1인 김치찌개 10,000원~, 김치볶음 1인 철판"], ["저녁", "구이·볶음 2인 30,000원~, 반주 수요"], ["객단가 13,000원", "점심 회전과 저녁 구이 매출을 함께 확보"]],
});
B1.photos.forEach((p, i) => p.push(["외관", "내부 좌석", "구이 한 판"][i]));
B1.menus.forEach((m, i) => { m.push(["돼지 김치찌개", "돼지김치구이 (2인)", "오징어 불고기", "돼지오징어 김치볶음"][i]); m.push(["10,000원~", "30,000원~", "2인 30,000원~ (제안)", "1인 13,000원 (제안)"][i]); });
Object.assign(B2, {
  title: "4. 1차 브랜드 ② 퓨전양식", name: "퓨전양식 (가칭)", cat: "퓨전양식  |  로드샵  |  평일 1~2인, 주말 가족",
  slogan: "혼자 와도 사각 피자 한 판, 둘이면 스테이크까지", kpiMenu: "1인 디트로이트 팬 피자",
  kpi: [["객단가", "11,000원"], ["오픈", "2027년 5~6월"], ["대표 메뉴", "1인 팬 피자 9,900원~"]],
  thumb: ["대표 메뉴 사진", ""],
  chart: { title: "혼자 왔을 때 최소 주문 금액 (원)", labels: ["퓨전양식 1인 팬 피자 (제안)", "코지하우스 스테이크", "국내 디트로이트 한 판 (2~3인)"], values: [9900, 13900, 24900], hi: [0], src: "출처: 카카오맵(2026.11~12), 모터 시티 메뉴" },
  storeKey: "40~50평대 매장   |   2인석 중심, 4인 부스 일부   |   피자 오븐 + 그릴   |   도우·소스 OEM 반조리",
  flow: [["진입가 9,900원~", "1인 팬 피자, 목살 스테이크"], ["대표 메뉴", "사각 디트로이트 피자로 찾아올 이유"], ["객단가 11,000원", "업셀링: 피자 + 스테이크 세트, 사이즈업, 토핑"]],
});
B2.photos.forEach((p, i) => p.push(["외관", "내부 좌석", "오픈 키친"][i]));
B2.menus.forEach((m, i) => { m.push(m[0]); m.push(["9,900원~ (제안)", "9,900원~ (제안)", "12,900원~ (제안)", "11,900원~ (제안)"][i]); });
Object.assign(B3, {
  title: "4. 1차 브랜드 ③ 퓨전일식", name: "퓨전일식 (가칭)", cat: "퓨전일식  |  로드샵  |  1호점 대학가·번화가 상권",
  slogan: "눈앞에서 부쳐 주는 오믈렛, 철판 함박, 골라 먹는 카레", kpiMenu: "즉석 몬스터 오믈렛",
  kpi: [["객단가", "14,000원"], ["오픈", "2027년 8~9월"], ["대표 메뉴", "몬스터 오믈렛 14,900원"]],
  thumb: [{ img: "db_dish.jpg", cap: "참고: DEARBROS 오사카 (현장 사진)" }, ""],
  chart: { title: "오믈렛·카레·함박 한 접시 가격 비교 (원)", labels: ["빗쿠리동키 함박 M (일본)", "CoCo이찌방야 기본오무카레", "디어브로스 M (오사카)", "몬스터 오믈렛 카레 (제안)", "브릭커리 함박에그카레", "서울 오므라이스 전문점"], values: [9784, 10000, 12169, 14900, 14900, 16000], hi: [3], src: "출처: polle 메뉴(2026.12), 디어브로스·빗쿠리동키 엔화 환산(822원/100엔), 각 매장 메뉴판(2026.11)" },
  storeKey: "30~40평대 매장 (가정)   |   조리 바 좌석 + 2인석   |   손님 앞 오믈렛 조리   |   카레·패티 OEM 반조리",
  flow: [["즉석 조리", "손님 앞에서 오믈렛 완성"], ["선택", "카레 3종, 철판 함박, 사이즈 단계"], ["객단가 14,000원", "업셀링: 사이즈업, 토핑"]],
});
B3.photos.forEach((p, i) => p.push(["외관과 대기 줄", "오픈 주방 즉석 조리", "사진 메뉴판과 사이즈"][i]));
B3.menus.forEach((m, i) => { m.push(m[0]); m.push(["14,900원~ (제안)", "9,900원~ (제안)", "13,900원~ (제안)", "14,900원~ (제안)"][i]); });
// 상권 판단 반영 (사용자 위임 2026-12-17): 창희옥 오피스(12-16 결정), 2호점은 안국·북촌·성수 같은 외지인 상권에서 검증
B1.info[2] = ["1호점 상권", "안국·북촌·성수 (핫플레이스 + 오피스 복합상권)"];
B3.info[2] = ["1호점 상권", "대학가, 번화가 (데이트, 혼밥 수요)"];

// ---------- 온라인 참고 사진 (2026-12-17, 출처는 images/web/sources.md) ----------
const SS = "참고: 삼산회관 (출처: 당근)";
B1.hero[0] = { img: "web/samsan_spread.jpg", cap: SS };
B1.thumb = [{ img: "web/samsan_jjigae.jpg", cap: SS }, ""];
B1.photos[0][0] = { img: "web/samsan_store.jpg", cap: SS };
B1.photos[1][0] = { img: "web/samsan_spread.jpg", cap: SS }; B1.photos[1][3] = "테이블 한 상";
B1.photos[2][0] = { img: "web/samsan_gui.jpg", cap: SS };
B1.menus[0][0] = { img: "web/samsan_jjigae.jpg", cap: SS };
B1.menus[1][0] = { img: "web/samsan_gui.jpg", cap: SS };
const PZ = "참고: 피자덕후 피자힙 (출처: 뽈레, 당근)";
B2.hero[0] = { img: "web/pizzaduck_detroit.jpg", cap: PZ };
B2.thumb = [{ img: "web/pizzahip_detroit.jpg", cap: PZ }, ""];
B2.photos[1][0] = { img: "web/kozy_store.jpg", cap: "참고: 코지하우스 (출처: 당근)" };
B2.menus[0][0] = { img: "web/pizzahip_detroit.jpg", cap: PZ };
B2.menus[1][0] = { img: "web/bikkuri_hamburg.jpg", cap: "참고: 빗쿠리동키 (출처: 공식 홈페이지)" };
B2.menus[2][0] = { img: "web/kozy_steak.jpg", cap: "참고: 코지하우스 (출처: 당근)" };
B3.menus[0][0] = { img: "db_dish.jpg", cap: "참고: DEARBROS 오사카 (현장 사진)" };

// ---------- 판매 메뉴 구성 (메뉴엔지니어링 역할: 시그니처, 진입, 업셀링) ----------
B1.board = {
  h: "점심 1인 찌개로 객수를 만들고 저녁 2인 구이로 객단가를 올리므로, 창희옥 메뉴는 시그니처 1종과 구이 3종, 사이드 4종으로 묶어 객단가 13,000원을 맞춰야 함",
  rows: [
    ["시그니처 메뉴", "돼지 김치찌개 (1인 뚝배기)", "1인 10,000원~", "점심 객수, 재방문"],
    ["식사 (1인)", "부대 김치찌개, 돼지오징어 김치볶음 1인 철판", "1인 1만원대", "점심 선택 폭"],
    ["구이 (2인~)", "돼지김치구이, 오징어 불고기, 돼지오징어 김치볶음 (부대 사리)", "2인 30,000원~", "저녁 객단가, 반주"],
    ["사이드", "김치말이국수, 김치 돈까스, 계란말이, 오징어 튀김", "추가 주문", "업셀링 (IPT)"],
    ["한정", "쭈꾸미 김치볶음", "3~5월 제철", "시즌 화제, 판매량 확인"],
  ],
  note: "메뉴는 '브랜드 전개 2차 보완' 엑셀과 사용자 결정(2026-12-17). 쭈꾸미는 국산 생산 감소로 상시 메뉴에서 제외하고 제철 한정. 가격은 찌개 1인 1만원~, 구이 2인 3만원~ 사용자 안.",
  b: "시그니처 메뉴 1종, 구이 3종, 사이드 4종",
  pics: [["web/samsan_jjigae.jpg", SS, "시그니처 돼지 김치찌개"], ["web/samsan_gui.jpg", SS, "구이 돼지김치구이"], ["web/ref_squid_bulgogi.jpg", "", "구이 오징어 불고기"], ["web/ref_kimchimari.jpg", "", "사이드 김치말이국수"]],
};
B2.board = {
  h: "혼자 오는 평일 손님은 1만원 안팎 단품으로, 주말 가족은 피자와 스테이크 세트로 받으므로, 퓨전양식 메뉴는 1인 팬 피자를 시그니처로 두고 목살 스테이크를 진입 메뉴로 묶어야 함",
  rows: [
    ["시그니처 메뉴", "1인 디트로이트 팬 피자 (사각 팬, 치즈 테두리)", "1만원 안팎", "찾아올 이유, 사진"],
    ["진입 메뉴", "큐브 목살 스테이크", "1만원 안팎", "가격 부담 축소 (소고기 제외)"],
    ["피자·파스타", "디트로이트 피자 (2~3인), 조각 피자, 파스타 (펜네, 리가토니)", "객단가 11,000원", "주말 가족, 공유"],
    ["세트", "피자 + 스테이크 세트, 사이즈업, 토핑 추가", "세트가", "업셀링 (객단가)"],
    ["사이드", "콘수프, 시저 샐러드, 치킨 윙, 갈릭 브레드", "추가 주문", "업셀링 (IPT)"],
  ],
  note: "메뉴는 '브랜드 전개 2차 보완' 엑셀(퓨전양식 레스토랑, 피자&파스타 통합)과 사용자 결정(진입 메뉴는 소고기 대신 목살 스테이크, 함박은 2026-12-18 퓨전일식으로 이동). 1인 팬 피자 9,900원~은 판단(제안), 국내 디트로이트 전문점 한 판 2~3인 15,800~31,900원(피자 시장 조사 2026-12-17).",
  b: "시그니처 1인 팬 피자, 진입 목살 스테이크, 세트로 업셀링",
  pics: [["web/pizzahip_detroit.jpg", PZ, "시그니처 1인 디트로이트 팬 피자"], ["web/bikkuri_hamburg.jpg", "참고: 빗쿠리동키 (출처: 공식 홈페이지)", "진입 함박스테이크"], ["web/kozy_steak.jpg", "참고: 코지하우스 (출처: 당근)", "진입 목살 스테이크"], ["web/ref_pasta.jpg", "", "파스타"]],
};
B3.board = {
  h: "눈앞에서 완성하는 오믈렛이 찾아올 이유이고 카레 3종과 함박이 선택을 만들므로, 퓨전일식은 몬스터 오믈렛 카레를 시그니처로, 철판 함박을 진입 메뉴로 두고 토핑은 2종으로 줄여야 함",
  rows: [
    ["시그니처 메뉴", "몬스터 오믈렛 카레 (손님 앞 즉석 조리)", "14,900원 (제안)", "찾아올 이유, 사진"],
    ["진입 메뉴", "철판 함박스테이크 (빗쿠리동키 참고), 카레라이스", "1만원 안팎", "가격 부담 축소"],
    ["카레", "철판볶음 카레, 스프 카레", "1만원대", "선택 폭, 겨울 수요"],
    ["사이즈·토핑", "5단계 사이즈, 인기 라벨, 단백질 토핑은 오픈 2종", "사이즈업, 토핑", "업셀링 (객단가)"],
    ["사이드", "가라아게, 교자, 일본식 돈카츠, 포테이토 샐러드", "추가 주문", "업셀링 (IPT)"],
  ],
  note: "메뉴는 '브랜드 전개 2차 보완' 엑셀과 사용자 결정(디어브로스식 즉석 오믈렛 + 철판볶음 카레, 스프 카레, 2026-12-18 빗쿠리동키식 함박 추가). 빗쿠리동키 레귤러 함박 M 1,190엔(2026-12-15 공식 메뉴, 환산 9,784원). 사이즈 단계와 인기 라벨은 사용자 현장 메모. 메뉴 형식 5종 x 단백질 4종 = 20종이라 오픈 메뉴 축소.",
  b: "시그니처 몬스터 오믈렛 카레, 진입 철판 함박, 카레 3종",
  pics: [["db_dish.jpg", "참고: DEARBROS 오사카 (현장 사진)", "시그니처 몬스터 오믈렛 카레"], ["web/ref_curry_rice.jpg", "", "카레라이스"], ["web/ref_teppan_curry.jpg", "", "철판볶음 카레"], ["web/ref_soup_curry.jpg", "", "스프 카레"]],
};
const REFCAP = {};
function pic(file, cap, label) {
  const ok = require("fs").existsSync(require("path").join(IMG_DIR, file));
  return ok ? { img: file, cap: cap || REFCAP[file] || "참고 이미지" } : label;
}
function vBoard(b) {
  const s = newSlide(b.title, b.board.note);
  headline(s, b.board.h);
  const pw = (CW - 0.45) / 4;
  b.board.pics.forEach((p, i) => {
    const x = L + i * (pw + 0.15);
    photo(s, x, 1.78, pw, 1.72, pic(p[0], p[1], p[2]), "");
    bigText(s, x, 3.52, pw, 0.28, p[2], 10.5, i === 0 ? RED : BLACK);
  });
  table(s, [["구분", "메뉴", "가격대", "메뉴 역할"], ...b.board.rows.map((r, i) => [i === 0 ? { t: r[0], c: RED } : r[0], i === 0 ? { t: r[1], c: RED } : r[1], r[2], r[3]])],
    L, 3.88, CW, [1.35, 4.75, 1.55, 2.08], { fontSize: 10, headSize: 10.5, rowH: [0.32, ...b.board.rows.map(() => 0.42)] });
  banner(s, b.board.b);
}

// ---------- 새 사진 자리 연결 (파일이 있으면 사진, 없으면 기존 자리 유지) ----------
function pickFirst(files, fallback) {
  for (const f of files) if (require("fs").existsSync(require("path").join(IMG_DIR, f))) return { img: f, cap: "" };
  return fallback;
}
B1.photos[0][0] = pickFirst(["web/samsan_store.jpg"], B1.photos[0][0]);
B1.menus[2][0] = pickFirst(["web/ref_squid_bulgogi.jpg"], B1.menus[2][0]);
B2.photos[0][0] = pickFirst(["web/ref_detroit_store.jpg"], B2.photos[0][0]);
B2.photos[1][0] = pickFirst(["web/kozy_store.jpg"], B2.photos[1][0]);
B2.menus[3][0] = pickFirst(["web/ref_pasta.jpg"], B2.menus[3][0]);
B3.menus[1][0] = pickFirst(["web/ref_curry_rice.jpg"], B3.menus[1][0]);
B3.menus[2][0] = pickFirst(["web/ref_teppan_curry.jpg"], B3.menus[2][0]);
B3.menus[3][0] = pickFirst(["web/ref_soup_curry.jpg"], B3.menus[3][0]);
B3.board.pics[0] = [require("fs").existsSync(require("path").join(IMG_DIR, "web/ref_omurice_curry.jpg")) ? "web/ref_omurice_curry.jpg" : "db_dish.jpg", "", "시그니처 몬스터 오믈렛 카레"];
B2.board.pics[3] = ["web/ref_pasta.jpg", "", "파스타"];
B1.photos[0][3] = "매장 내부";
B2.photos[0][3] = "매장 분위기";
B2.photos[2][0] = pickFirst(["web/ref_set_meal.jpg"], B2.photos[2][0]); B2.photos[2][3] = "주말 가족 테이블";
// 우대갈비피자 (피자덕후) 사진: 히어로는 연출 컷, 시그니처 메뉴는 근접 컷
B2.hero[0] = pickFirst(["web/pizzaduck_udae_3.jpg"], B2.hero[0]);
B2.thumb = [pickFirst(["web/pizzaduck_detroit.jpg"], B2.thumb[0]), ""];
B2.menus[0][0] = pickFirst(["web/pizzaduck_detroit.jpg"], B2.menus[0][0]);
B2.menus[2][0] = pickFirst(["web/kozy_steak_top.jpg"], B2.menus[2][0]);
B2.board.pics[2][0] = "web/kozy_steak_top.jpg";
B2.board.pics[0] = ["web/pizzaduck_detroit.jpg", "", "시그니처 1인 디트로이트 팬 피자"];
// 퓨전일식: CoCo·요시노야 대신 호주 WakuWaku, 門司港 伽哩本舗 야키카레 (2026-12-17 사용자 지시)
B1.menus[3][0] = pickFirst(["web/ref_osam_kimchi.jpg"], B1.menus[3][0]);
B3.menus[0][0] = pickFirst(["web/waku_omurice.jpg"], B3.menus[0][0]);
B3.menus[1][0] = pickFirst(["web/waku_menu_2.jpg"], B3.menus[1][0]);
B3.menus[2][0] = pickFirst(["web/mojiko_yakicurry_2.jpg", "web/mojiko_yakicurry.jpg"], B3.menus[2][0]);
B3.menus[3][0] = pickFirst(["web/waku_soup_curry.jpg"], B3.menus[3][0]);
B3.board.pics = [["web/waku_omurice.jpg", "", "시그니처 몬스터 오믈렛 카레"], ["web/waku_menu_2.jpg", "", "카레 한 상"], ["web/mojiko_yakicurry.jpg", "", "철판볶음 카레"], ["web/waku_soup_curry.jpg", "", "스프 카레"]];

// ---------- 2026-12-18 사용자 결정: 함박은 퓨전일식, 스테이크는 양식 ----------
B2.menus[1][0] = pickFirst(["web/pizzahip_detroit.jpg"], B2.menus[1][0]);
B2.board.pics[1] = ["web/pizzahip_detroit.jpg", "", "디트로이트 피자 (2~3인)"];
B3.menus[1][0] = pickFirst(["web/bikkuri_hamburg.jpg"], B3.menus[1][0]);
B3.board.pics[1] = ["web/bikkuri_hamburg.jpg", "", "진입 철판 함박스테이크"];
// ==================== 본문 (도표·사진 위주) ====================
const LIGHT = "D9E2F3";
function bigText(s, x, y, w, h, text, size, color = BLACK, align = "center") {
  s.addText(text, { x, y, w, h, fontFace: F, fontSize: size, bold: true, color, align, valign: "middle", margin: 0, isTextBox: true });
}
function kpi(s, x, y, w, h, label, value, color = NAVY) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: GRAY }, line: { color: "BFBFBF", width: 0.75 } });
  bigText(s, x, y + 0.06, w, 0.28, label, 9.5, MID);
  bigText(s, x, y + 0.32, w, h - 0.38, value, 15, color);
}
function barChart(s, x, y, w, h, c) {
  bigText(s, x, y, w, 0.3, c.title, 11, BLACK);
  const colors = c.labels.map((l, i) => (c.hi && c.hi.includes(i) ? RED : NAVY));
  s.addChart(pres.charts.BAR, [{ name: c.title, labels: c.labels, values: c.values }], {
    x, y: y + 0.3, w, h: h - 0.55, barDir: c.dir || "bar", chartColors: colors, varyColors: true,
    catAxisLabelFontFace: F, catAxisLabelFontSize: 9, catAxisLabelColor: BLACK, valAxisHidden: true,
    valGridLine: { style: "none" }, showValue: true, dataLabelFontFace: F, dataLabelFontSize: 9, dataLabelFontBold: true,
    dataLabelFormatCode: c.fmt || "#,##0", catAxisOrientation: (c.dir || "bar") === "bar" ? "maxMin" : "minMax",
    showLegend: false, barGapWidthPct: 45,
  });
  bigText(s, x, y + h - 0.25, w, 0.25, c.src, 8.5, MID);
}

// ---------- 디저트 메가 프랜차이즈 후보: Yo-Chi (2026-12-21 사용자 지시, 1차) ----------
{
  const s = newSlide("디저트 메가 프랜차이즈 후보: Yo-Chi (1차)", "사용자 지시(2026-12-21): 호주 Yo-Chi 접목을 마스터프랜차이즈 또는 메가프랜차이즈 형태로 한 장에 정리, 논리는 '레드망고, 캔모아: 유행은 돌아온다'와 '요아정의 성공과 연결'. 근거는 사용자 작성 '한국 디저트·베이커리 트렌드 2000~2026'(초안)과 조사 파일(20261221/조사/요치_요아정_조사.md). 캔모아 1998년 1호점, 500개 이상 → 2026-01 전국 11곳(경인일보 2026-01-21, 사용자 초안은 1999년 1호점, 현재 9곳). 레드망고 2003-02 1호점 → 2005-07 166개 → 2015-09 국내 10개 미만. 요아정 가맹점 99개(2021 말) → 700여 개(2026-07, 검색 요약), 본사 매출 51억(2023) → 597억 5,000만원(2025, 공시 집계), 2024-07 인수 금액 400억원. Yo-Chi: 2012-09 멜버른 1호점, 호주 4개(2020-07) → 83개(2026-12-21 공식 매장 목록 집계), 전 매장 직영, 해외는 싱가포르(2025-08), 런던(2026-08), 댈러스(2026-10), 방콕(2026-10), 100g당 4.20호주달러, 토핑 40종 이상, 23시 이후 영업 매장 69%. 공식 문의 페이지에 해외 파트너 모집 문구가 있으나 독점 사업권을 넘긴 사례는 확인되지 않았고, 발표된 해외 파트너 형태는 미국 합작뿐(검색 요약). 본사가 꼽은 아시아 다음 시장은 태국, 중국, 일본이고 한국 언급은 없음. 국내 셀프서비스 무게 과금 요거트 아이스크림 매장은 조사에서 찾지 못함. 요아정은 650~700개에서 정체, 2위 브랜드는 경영권 매각 추진(2026-12, 검색 요약). 사진은 Yo-Chi 공식 사진.");
  headline(s, "요거트 아이스크림은 레드망고 이후 20년 만에 요아정으로 돌아왔고 매장에서 직접 담는 형식은 국내에 없으므로, 호주 Yo-Chi의 한국 사업권을 확보해 다점포로 운영하는 안을 검토해야 함");
  // 1) 유행은 돌아옴
  subhead(s, "1) 유행은 돌아옴: 형식만 바뀜", L, 1.76, CW);
  const sw = CW / 4;
  [["캔모아 (1998~)", "공간, 가성비, 무한리필", "500개 이상 → 11곳"],
   ["레드망고 (2003~)", "웰빙 요거트 아이스크림", "2년 만에 166개 → 10개 미만"],
   ["요아정 (2021~)", "배달 + 토핑 커스텀", "99개 → 700여 개"],
   ["다음: 매장 체험형", "직접 담고 무게로 계산", "국내 셀프서비스 매장 없음"]].forEach((v, i) => {
    const x = L + i * sw;
    chevron(s, x, 2.1, sw + (i < 3 ? 0.06 : 0), 0.52, v[0], 12.5, i === 3 ? RED : NAVY);
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.04, y: 2.68, w: sw - 0.12, h: 0.72, fill: { color: GRAY }, line: { color: GRAY } });
    bigText(s, x + 0.04, 2.7, sw - 0.12, 0.34, v[1], 10.5, BLACK);
    bigText(s, x + 0.04, 3.04, sw - 0.12, 0.34, v[2], 10.5, i === 3 ? RED : NAVY);
  });
  // 2) 요아정, 3) Yo-Chi
  const y2 = 3.56, h2 = 1.72, pw = 2.15;
  photo(s, L, y2, pw, h2, { img: "web/yochi_cup.jpg", cap: "" }, "");
  const mx = L + pw + 0.15, mw = 3.55, rx = mx + mw + 0.15, rw = CW - pw - mw - 0.3;
  headerBox(s, mx, y2, mw, 0.34, "2) 요아정이 증명한 것, 남겨 둔 자리", NAVY, 11);
  textBox(s, mx, y2 + 0.34, mw, h2 - 0.34, [
    { t: "증명: 토핑을 직접 고르는 수요", c: NAVY, s: 10.5, after: 1 },
    { t: "본사 매출 51억 → 597억 (2023 → 2025)", s: 10, after: 5 },
    { t: "남겨 둔 자리: 매장에서 직접 담는 체험", c: RED, s: 10.5, after: 1 },
    { t: "배달과 카운터 판매 중심, 700개 안팎에서 정체", s: 10 },
  ], { border: NAVY, valign: "middle", margin: [3, 6, 3, 6] });
  headerBox(s, rx, y2, rw, 0.34, "3) Yo-Chi (호주, 2012~)", RED, 11);
  const tw = (rw - 0.14) / 3;
  [["83개", "호주 전 매장 직영\n(2020년 4개)"], ["4개국", "싱가포르, 영국,\n미국, 태국 진출"], ["셀프서비스", "100g당 4.2호주달러\n토핑 40종 이상"]].forEach((t, i) => {
    const x = rx + i * (tw + 0.07);
    s.addShape(pres.shapes.RECTANGLE, { x, y: y2 + 0.4, w: tw, h: h2 - 0.4, fill: { color: GRAY }, line: { color: "D9D9D9" } });
    bigText(s, x, y2 + 0.46, tw, 0.5, t[0], t[0].length > 4 ? 13 : 19, RED);
    bigText(s, x + 0.03, y2 + 0.96, tw - 0.06, 0.7, t[1], 9, BLACK);
  });
  // 4) 사업 형태
  const y3 = 5.42, cw3 = 6.3 / 3;
  [["한국 사업권 확보", "마스터프랜차이즈 또는 합작"], ["아모제 다점포 운영", "메가프랜차이즈 방식"], ["자사 입지 출점", "백화점, 몰, 컨세션"]].forEach((v, i) => {
    const x = L + i * cw3;
    chevron(s, x, y3, cw3 + (i < 2 ? 0.06 : 0), 0.46, v[0], 11.5, i === 0 ? RED : NAVY);
    bigText(s, x, y3 + 0.5, cw3 - 0.1, 0.36, v[1], 10, BLACK);
  });
  const bx = L + 6.45, bw = CW - 6.45;
  headerBox(s, bx, y3, bw, 0.3, "확인할 것", "7F7F7F", 10);
  textBox(s, bx, y3 + 0.3, bw, 0.58, [
    { t: "해외 파트너는 모집 중이나 독점 사업권을 준 사례는 미확인", s: 9, after: 1 },
    { t: "국내 유행의 정체, 유사 브랜드 20여 개", s: 9 },
  ], { border: "7F7F7F", valign: "middle", margin: [2, 5, 2, 5] });
  banner(s, "요아정이 만든 수요를 매장 체험으로, Yo-Chi 한국 사업권 검토");
}
(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
