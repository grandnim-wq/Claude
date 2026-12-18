// 아모제 퓨처랩 신규 브랜드 사업계획 (회장 브리핑, 2026-12-23) 생성 스크립트
// 본문은 도표·사진 위주, 부록은 표와 상세. 브랜드별 본문 3장: 콘셉트와 시장 근거, 매장 이미지, 메뉴. 회색 점선 상자는 사진 자리
// v3 원칙: 상위 전략(배경, 미션, 역할, 포트폴리오) 먼저, 3단계 검증, 표준 모델과 손익 양식, 쉬운 보고서 문장(writing-craft rules-ko.md 8장)
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "23_퓨처랩_신규브랜드_사업계획_전체본.pptx";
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
  title: "5. 1차 브랜드 ① 창희옥", name: "창희옥", cat: "한식  |  로드샵  |  안국·북촌·성수 복합상권",
  slogan: "점심엔 김치찌개 한 그릇, 저녁엔 김치구이 한 판", kpiMenu: "1인 돼지김치찌개",
  kpi: [["객단가", "13,000원"], ["오픈", "2027년 3~4월"], ["대표 메뉴", "찌개 1만원~"]],
  thumb: ["대표 메뉴 사진", ""],
  chart: { title: "김치찌개·오징어 전문 브랜드 매장 수 (2025년 말, 개)", labels: ["백채김치찌개", "배부장찌개", "강순자김치찌개", "해탄 (오징어)", "군산오징어"], values: [188, 65, 61, 60, 13], src: "출처: 공정위 가맹사업 정보공개서 요약 공시 (2025 실적)" },
  storeKey: "30~40평대 랜드마크 매장   |   1인석·2인석 중심   |   찌개 화구와 구이 화구 분리   |   매장 김치 숙성",
  flow: [["점심", "1인 김치찌개 10,000원~, 김치볶음 1인 철판"], ["저녁", "구이·볶음 2인 30,000원~, 반주 수요"], ["객단가 13,000원", "점심 회전과 저녁 구이 매출을 함께 확보"]],
});
B1.photos.forEach((p, i) => p.push(["외관", "내부 좌석", "구이 한 판"][i]));
B1.menus.forEach((m, i) => { m.push(["돼지 김치찌개", "돼지김치구이 (2인)", "오징어 불고기", "돼지오징어 김치볶음"][i]); m.push(["10,000원~", "30,000원~", "2인 30,000원~ (제안)", "1인 13,000원 (제안)"][i]); });
Object.assign(B2, {
  title: "5. 1차 브랜드 ② 퓨전양식", name: "퓨전양식 (가칭)", cat: "퓨전양식  |  로드샵  |  평일 1~2인, 주말 가족",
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
  title: "5. 1차 브랜드 ③ 퓨전일식", name: "퓨전일식 (가칭)", cat: "퓨전일식  |  로드샵  |  1호점 대학가·번화가 상권",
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

// ---------- 판매 메뉴 구성 (메뉴엔지니어링 역할: Star, 진입, 업셀링) ----------
B1.board = {
  h: "점심 1인 찌개로 객수를 만들고 저녁 2인 구이로 객단가를 올리므로, 창희옥 메뉴는 Star 1종과 구이 3종, 사이드 4종으로 묶어 객단가 13,000원을 맞춰야 함",
  rows: [
    ["Star 메뉴", "돼지 김치찌개 (1인 뚝배기)", "1인 10,000원~", "점심 객수, 재방문"],
    ["식사 (1인)", "부대 김치찌개, 돼지오징어 김치볶음 1인 철판", "1인 1만원대", "점심 선택 폭"],
    ["구이 (2인~)", "돼지김치구이, 오징어 불고기, 돼지오징어 김치볶음 (부대 사리)", "2인 30,000원~", "저녁 객단가, 반주"],
    ["사이드", "김치말이국수, 김치 돈까스, 계란말이, 오징어 튀김", "추가 주문", "업셀링 (IPT)"],
    ["한정", "쭈꾸미 김치볶음", "3~5월 제철", "시즌 화제, 판매량 확인"],
  ],
  note: "메뉴는 '브랜드 전개 2차 보완' 엑셀과 사용자 결정(2026-12-17). 쭈꾸미는 국산 생산 감소로 상시 메뉴에서 제외하고 제철 한정. 가격은 찌개 1인 1만원~, 구이 2인 3만원~ 사용자 안.",
  b: "Star 메뉴 1종, 구이 3종, 사이드 4종",
  pics: [["web/samsan_jjigae.jpg", SS, "Star 돼지 김치찌개"], ["web/samsan_gui.jpg", SS, "구이 돼지김치구이"], ["web/ref_squid_bulgogi.jpg", "", "구이 오징어 불고기"], ["web/ref_kimchimari.jpg", "", "사이드 김치말이국수"]],
};
B2.board = {
  h: "혼자 오는 평일 손님은 1만원 안팎 단품으로, 주말 가족은 피자와 스테이크 세트로 받으므로, 퓨전양식 메뉴는 1인 팬 피자를 Star로 두고 목살 스테이크를 진입 메뉴로 묶어야 함",
  rows: [
    ["Star 메뉴", "1인 디트로이트 팬 피자 (사각 팬, 치즈 테두리)", "1만원 안팎", "찾아올 이유, 사진"],
    ["진입 메뉴", "큐브 목살 스테이크", "1만원 안팎", "가격 부담 축소 (소고기 제외)"],
    ["피자·파스타", "디트로이트 피자 (2~3인), 조각 피자, 파스타 (펜네, 리가토니)", "객단가 11,000원", "주말 가족, 공유"],
    ["세트", "피자 + 스테이크 세트, 사이즈업, 토핑 추가", "세트가", "업셀링 (객단가)"],
    ["사이드", "콘수프, 시저 샐러드, 치킨 윙, 갈릭 브레드", "추가 주문", "업셀링 (IPT)"],
  ],
  note: "메뉴는 '브랜드 전개 2차 보완' 엑셀(퓨전양식 레스토랑, 피자&파스타 통합)과 사용자 결정(진입 메뉴는 소고기 대신 목살 스테이크, 함박은 2026-12-18 퓨전일식으로 이동). 1인 팬 피자 9,900원~은 판단(제안), 국내 디트로이트 전문점 한 판 2~3인 15,800~31,900원(피자 시장 조사 2026-12-17).",
  b: "Star 1인 팬 피자, 진입 목살 스테이크, 세트로 업셀링",
  pics: [["web/pizzahip_detroit.jpg", PZ, "Star 1인 디트로이트 팬 피자"], ["web/bikkuri_hamburg.jpg", "참고: 빗쿠리동키 (출처: 공식 홈페이지)", "진입 함박스테이크"], ["web/kozy_steak.jpg", "참고: 코지하우스 (출처: 당근)", "진입 목살 스테이크"], ["web/ref_pasta.jpg", "", "파스타"]],
};
B3.board = {
  h: "눈앞에서 완성하는 오믈렛이 찾아올 이유이고 카레 3종과 함박이 선택을 만들므로, 퓨전일식은 몬스터 오믈렛 카레를 Star로, 철판 함박을 진입 메뉴로 두고 토핑은 2종으로 줄여야 함",
  rows: [
    ["Star 메뉴", "몬스터 오믈렛 카레 (손님 앞 즉석 조리)", "14,900원 (제안)", "찾아올 이유, 사진"],
    ["진입 메뉴", "철판 함박스테이크 (빗쿠리동키 참고), 카레라이스", "1만원 안팎", "가격 부담 축소"],
    ["카레", "철판볶음 카레, 스프 카레", "1만원대", "선택 폭, 겨울 수요"],
    ["사이즈·토핑", "5단계 사이즈, 인기 라벨, 단백질 토핑은 오픈 2종", "사이즈업, 토핑", "업셀링 (객단가)"],
    ["사이드", "가라아게, 교자, 일본식 돈카츠, 포테이토 샐러드", "추가 주문", "업셀링 (IPT)"],
  ],
  note: "메뉴는 '브랜드 전개 2차 보완' 엑셀과 사용자 결정(디어브로스식 즉석 오믈렛 + 철판볶음 카레, 스프 카레, 2026-12-18 빗쿠리동키식 함박 추가). 빗쿠리동키 레귤러 함박 M 1,190엔(2026-12-15 공식 메뉴, 환산 9,784원). 사이즈 단계와 인기 라벨은 사용자 현장 메모. 메뉴 형식 5종 x 단백질 4종 = 20종이라 오픈 메뉴 축소.",
  b: "Star 몬스터 오믈렛 카레, 진입 철판 함박, 카레 3종",
  pics: [["db_dish.jpg", "참고: DEARBROS 오사카 (현장 사진)", "Star 몬스터 오믈렛 카레"], ["web/ref_curry_rice.jpg", "", "카레라이스"], ["web/ref_teppan_curry.jpg", "", "철판볶음 카레"], ["web/ref_soup_curry.jpg", "", "스프 카레"]],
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
B3.board.pics[0] = [require("fs").existsSync(require("path").join(IMG_DIR, "web/ref_omurice_curry.jpg")) ? "web/ref_omurice_curry.jpg" : "db_dish.jpg", "", "Star 몬스터 오믈렛 카레"];
B2.board.pics[3] = ["web/ref_pasta.jpg", "", "파스타"];
B1.photos[0][3] = "매장 내부";
B2.photos[0][3] = "매장 분위기";
B2.photos[2][0] = pickFirst(["web/ref_set_meal.jpg"], B2.photos[2][0]); B2.photos[2][3] = "주말 가족 테이블";
// 우대갈비피자 (피자덕후) 사진: 히어로는 연출 컷, Star 메뉴는 근접 컷
B2.hero[0] = pickFirst(["web/pizzaduck_udae_3.jpg"], B2.hero[0]);
B2.thumb = [pickFirst(["web/pizzaduck_detroit.jpg"], B2.thumb[0]), ""];
B2.menus[0][0] = pickFirst(["web/pizzaduck_detroit.jpg"], B2.menus[0][0]);
B2.menus[2][0] = pickFirst(["web/kozy_steak_top.jpg"], B2.menus[2][0]);
B2.board.pics[2][0] = "web/kozy_steak_top.jpg";
B2.board.pics[0] = ["web/pizzaduck_detroit.jpg", "", "Star 1인 디트로이트 팬 피자"];
// 퓨전일식: CoCo·요시노야 대신 호주 WakuWaku, 門司港 伽哩本舗 야키카레 (2026-12-17 사용자 지시)
B1.menus[3][0] = pickFirst(["web/ref_osam_kimchi.jpg"], B1.menus[3][0]);
B3.menus[0][0] = pickFirst(["web/waku_omurice.jpg"], B3.menus[0][0]);
B3.menus[1][0] = pickFirst(["web/waku_menu_2.jpg"], B3.menus[1][0]);
B3.menus[2][0] = pickFirst(["web/mojiko_yakicurry_2.jpg", "web/mojiko_yakicurry.jpg"], B3.menus[2][0]);
B3.menus[3][0] = pickFirst(["web/waku_soup_curry.jpg"], B3.menus[3][0]);
B3.board.pics = [["web/waku_omurice.jpg", "", "Star 몬스터 오믈렛 카레"], ["web/waku_menu_2.jpg", "", "카레 한 상"], ["web/mojiko_yakicurry.jpg", "", "철판볶음 카레"], ["web/waku_soup_curry.jpg", "", "스프 카레"]];

// ---------- 2026-12-18 사용자 결정: 함박은 퓨전일식, 스테이크는 양식 ----------
B2.menus[1][0] = pickFirst(["web/pizzahip_detroit.jpg"], B2.menus[1][0]);
B2.board.pics[1] = ["web/pizzahip_detroit.jpg", "", "디트로이트 피자 (2~3인)"];
B3.menus[1][0] = pickFirst(["web/bikkuri_hamburg.jpg"], B3.menus[1][0]);
B3.board.pics[1] = ["web/bikkuri_hamburg.jpg", "", "진입 철판 함박스테이크"];
// ---------- 1. 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("퓨처랩 신규 브랜드 사업계획 (전체본)", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("1차 3개 브랜드(창희옥, 퓨전양식, 퓨전일식) 개발과 런칭", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addText("2026. 12  아모제 퓨처랩", { x: 1.0, y: 4.35, w: 9.05, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
  s.addNotes("2026-12-23 회장 브리핑용. 근거: 사용자 작성 '브랜드 전개 2차' 엑셀(2026-12-17), 1차 브랜드 결정(2026-12-17 사용자), 3C 분석(2026-12-02), 사업전개 전략안 v10(2026-12-14), 한식2 포맷 비교(2026-12-16), 가성비 패밀리레스토랑 4개국 분석(2026-12). 브랜드별 3장(콘셉트, 매장과 인테리어, 메뉴와 런칭)은 같은 양식으로, 회색 점선 상자는 사진을 넣을 자리임. 검증하지 못한 숫자와 사용자가 정할 값은 [ ].");
}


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


// ==================== 보고 요지: 왜 지금인가 ====================
function pageWhyNow() {
  const s = newSlide("보고 요지", "전개 흐름은 사용자 지시(2026-12-17 3차): 랜드마크 브랜드 → 백화점 입점 → 컨세션 확장 → 로드샵 확장 → 가맹 확대. 같은 날 앞선 순서(직영 추가·유닛 표준화 → 모델샵 전환 뒤 컨세션 → 직·가맹 다점포)를 대체. 컨세션은 2028년 표기, 가맹은 직영 1년 운영 뒤 정보공개서 등록. 파일럿샵 월매출 1.2억, 모델샵 투자 3억·월 순이익 1,000만은 사용자 목표. 백화점의 기존 델리 매장 리뉴얼·철수 요구는 사용자 확인. HMSHost 가맹 브랜드 매장 396 → 181개(2016 → 2025)는 FRANdata 순위 원문 확인(컨세션사업자 가맹운영 조사 2026-12-17).");
  headline(s, "우량 점포는 많으나 줄 서는 브랜드가 필요하고 2028년 확장 전 검증 기간은 2027년 한 해뿐이므로, 랜드마크 1호점 3곳을 지금 착수해 백화점, 컨세션에 넣을 브랜드를 만들어야 함");
  const sw = CW / 5;
  const st = [
    ["랜드마크 브랜드", ["2027 로드샵 1호점 3곳", "월매출 1.2억 목표"]],
    ["백화점 입점", ["6개월 판정 통과 뒤", "델리 리뉴얼 자리 입점"]],
    ["컨세션 확장", ["2028 모델샵 전환 뒤", "입찰, 자사 사업장 입점"]],
    ["로드샵 확장", ["모델샵 투자 3억", "월 순이익 1,000만 목표"]],
    ["가맹 확대", ["직영 1년 운영 뒤", "가맹금, 로열티, 물류 수익"]],
  ];
  st.forEach((v, i) => {
    const x = L + i * sw;
    chevron(s, x, 1.82, sw + (i < 4 ? 0.06 : 0), 0.72, v[0], 13.5, i === 0 ? RED : NAVY);
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.04, y: 2.62, w: sw - 0.12, h: 0.95, fill: { color: GRAY }, line: { color: GRAY } });
    bigText(s, x + 0.04, 2.66, sw - 0.12, 0.44, v[1][0], 10.5, BLACK);
    bigText(s, x + 0.04, 3.08, sw - 0.12, 0.44, v[1][1], 10.5, i === 0 || i === 3 ? RED : NAVY);
  });
  subhead(s, "이 사업을 지금 해야 하는 이유", L, 3.72, CW);
  const tw = (CW - 0.3) / 3;
  [["우량 점포에 줄 서는 브랜드를", "백화점, 컨세션 매장 자리를 이미 운영 중", "그 자리에 넣을 자사 대표 브랜드가 과제", NAVY],
   ["백화점의 리뉴얼 요청", "기존 델리 매장 자리가 대상", "넣을 브랜드가 있어야 자리를 지킴", RED],
   ["2028", "올림픽 전략 확장 첫해 (2028~2031)", "2027년에 열어야 2028년에 넣음", NAVY]].forEach((t, i) => {
    const x = L + i * (tw + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 4.08, w: tw, h: 1.55, fill: { color: WHITE }, line: { color: t[3], width: 1.25 } });
    bigText(s, x, 4.14, tw, 0.55, t[0], i === 2 ? 22 : 16, t[3]);
    bigText(s, x + 0.08, 4.7, tw - 0.16, 0.42, t[1], 9.5, BLACK);
    bigText(s, x + 0.08, 5.14, tw - 0.16, 0.4, t[2], 10.5, t[3]);
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.78, w: CW, h: 0.55, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, 5.78, CW, 0.55, "2027 투자 15억 (보증금 4.5억은 회수)   |   1호점 1곳: 투자 5억, 월매출 1.2억, 월 순이익 1,500만 목표", 12, NAVY);
  banner(s, "승인 요청: 3개 브랜드 개발 착수, 본사 인력 5명 채용 (투자 15억은 1월)");
}

// ==================== 경쟁력과 랜드마크 장치 ====================
function pageEdge(title) {
  const s = newSlide(title, "회장 관점 검토 반영(질문 2, 3). 경쟁 숫자: 백채김치찌개 188개, 해탄 60개(공정위 정보공개서 요약 공시, 2025), 해탄 1인 14,000원, 코지하우스 스테이크 13,900원, 국내 디트로이트 전문점 2~3인 한 판 15,800~31,900원, CoCo 기본 카레 7,900원·아비꼬 7,800원(polle 메뉴), 이쿠라 더현대 서울 눈앞 철판 오믈렛(2026-10). 차별점과 장면은 판단(제안).");
  headline(s, "경쟁 브랜드가 이미 수요를 보여 준 메뉴에 1인 가격과 손님 앞 조리 장면을 더하므로, 세 브랜드는 Star 메뉴 한 장면으로 1호점 대기 줄을 만들어야 함");
  const rows = [
    ["직접 경쟁", "백채김치찌개 188개 (1인 찌개)\n해탄 60개 (오징어 1인 14,000원)", "코지하우스 (스테이크 13,900원)\n디트로이트 전문점 (2~3인 2만원대)", "아비꼬·CoCo (기본 카레 7,900원)\n이쿠라 (눈앞 철판 오믈렛)"],
    ["우리 차별점", "점심 1인 찌개 + 저녁 구이·김치볶음\n매장 숙성 김치", "1인 디트로이트 팬 피자 1만원 안팎\n피자 + 스테이크 세트", "손님 앞 오믈렛 + 철판 카레, 함박\n사이즈 5단계"],
    ["줄을 세우는 장면", "끓는 찌개 국자 컷, 철판 김치구이 한 판", "사각 팬 치즈 테두리, 우대갈비 토핑 컷", "오믈렛 가르기, 지글거리는 철판"],
    ["2028 컨세션 단품", "1인 김치찌개 정식", "1인 팬 피자 + 파스타", "카레, 함박 1인 단품"],
  ];
  const hx = [L, L + 1.55], cw = (CW - 1.55) / 3;
  headerBox(s, L, 1.8, 1.5, 0.45, "구분", NAVY, 11.5);
  ["창희옥", "퓨전양식", "퓨전일식"].forEach((n, i) => headerBox(s, L + 1.55 + i * cw, 1.8, cw - 0.05, 0.45, n, i === 0 ? RED : NAVY, 13));
  const rh = [1.0, 1.0, 0.85, 0.7];
  let y = 2.3;
  rows.forEach((r, k) => {
    headerBox(s, L, y, 1.5, rh[k] - 0.05, r[0], "7F7F7F", 11);
    r.slice(1).forEach((t, i) => {
      const x = L + 1.55 + i * cw;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: cw - 0.05, h: rh[k] - 0.05, fill: { color: k === 2 ? GRAY : WHITE }, line: { color: "BFBFBF" } });
      bigText(s, x + 0.05, y, cw - 0.15, rh[k] - 0.05, t, 10.5, k === 1 ? NAVY : BLACK);
    });
    y += rh[k];
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: y + 0.08, w: CW, h: 0.5, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, y + 0.08, CW, 0.5, "아모제 자산: 컨세션·백화점 판로, 통합구매 (경영기획실 구매팀), 퀄리티실 품질 관리", 11.5, NAVY);
  banner(s, "검증된 수요 + 1인 가격 + 손님 앞 조리 장면");
}

// ==================== 1호점 오픈 마케팅 ====================
function pageMarketing(title) {
  const s = newSlide(title, "회장 관점 검토 반영(질문 4). 순서 원칙은 사용자 확정(상품 정비 전, 평점이 낮은 상태에서는 유입 확대를 권하지 않음). 인플루언서·체험단은 3개월 중간 판정 통과 뒤 집행(사업전개 전략안 운영 원칙). 마케팅비는 표준 손익 모델 제경비 10% 안에서 집행(판단).");
  headline(s, "대표 메뉴가 사진과 영상으로 퍼져야 1호점 앞에 대기 줄이 생기므로, 오픈 전 시딩, 오픈 뒤 평점 확보, 평점 확인 뒤 유입 확대 순서로 바이럴을 집행해야 함");
  const st = [["오픈 전 4주\n시딩", ["Star 메뉴 촬영 컷, 숏폼", "인스타그램 티징, 지역 커뮤니티", "네이버 플레이스, 카카오맵 등록"]],
              ["오픈 0~3개월\n평점 확보", ["리뷰 관리, 재방문 쿠폰", "대표 메뉴 언급 리뷰 모니터링", "메뉴, 서비스 즉시 보완"]],
              ["중간 판정 통과 뒤\n유입 확대", ["인플루언서, 체험단 집행", "지역 매체, SNS 광고", "2호점 상권 사전 노출"]]];
  const sw = CW / 3;
  st.forEach((v, i) => {
    const x = L + i * sw;
    chevron(s, x, 1.85, sw + (i < 2 ? 0.05 : 0), 0.85, v[0], 13, i === 0 ? RED : NAVY);
    textBox(s, x + 0.05, 2.8, sw - 0.15, 1.45, v[1].map(t => ({ t, b: true, s: 11, after: 3 })), { fill: GRAY, valign: "middle" });
  });
  subhead(s, "관리 지표", L, 4.4, CW);
  [["플레이스 평점", "오픈 3개월"], ["리뷰 속 대표 메뉴 언급", "매월"], ["저장, 공유 수", "매주"], ["피크타임 대기시간", "매일"]].forEach((k, i) => {
    const w = (CW - 0.45) / 4, x = L + i * (w + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 4.75, w, h: 0.95, fill: { color: WHITE }, line: { color: NAVY, width: 1 } });
    bigText(s, x, 4.8, w, 0.5, k[0], 13, NAVY);
    bigText(s, x, 5.28, w, 0.35, k[1], 10.5, MID);
  });
  textBox(s, L, 5.85, CW, 0.5, [{ t: "담당: 바이럴 마케팅 1명 (2월 채용), 마케팅비는 표준 손익 모델 제경비 10% 안에서 집행", s: 11, c: NAVY }], { fill: "D9E2F3", valign: "middle" });
  banner(s, "시딩 → 평점 확보 → 유입 확대 → 재방문 팬덤");
}

// ==================== 메가프랜차이즈 트랙 ====================
function pageMega1(title) {
  const s = newSlide(title, "출처: SCF(주식회사 에쓰씨에프) 회사소개서 2026.07(사용자 제공). 법인 설립 4년 만에 누적 매출 400억 원 이상, 직영 매장(순수 직영 + 파트너십 운영) 2023년 8개 → 2024년 17개 → 2025년 33개 → 2026년 상반기 40개 → 2026년 하반기 50개(예정). 2023년 담솥, 까몬, 양산도 등 타사 브랜드 매장으로 시작해 일부 매장은 매각. 2024년 카츠쇼신, 크래킹커피, 이관복명장냉면 자체 브랜드 런칭. 2026년 기준 자체 브랜드 9개(크래킹커피, 아르케나인, 카츠쇼신, 어슬, 올리멘, 도담게장, 이관복명장냉면, 이문면옥, 두툼해), 인큐베이팅·직영 운영 브랜드 9개(석암생소금구이, 달맞이광장바베큐, 석문어, 느루집, 죠죠, 까몬, 담솥, 더타코부스, 양은이네). 판교아브뉴프랑 한 상업시설에 다수 브랜드를 모아 운영. 교육·컨설팅 법인(스페이스콘텐츠랩) 별도.");
  headline(s, "SCF는 타사 브랜드 매장 운영으로 시작해 4년 만에 직영 50개(예정)와 자체 브랜드 9개를 만들었으므로, 아모제도 잘되는 브랜드 운영으로 노하우를 쌓는 트랙을 검토해야 함");
  const lw = 4.55;
  barChart(s, L, 1.78, lw, 2.9, { title: "SCF 직영·파트너십 매장 수 (개)", labels: ["2023", "2024", "2025", "2026 상반기", "2026 하반기 (예정)"], values: [8, 17, 33, 40, 50], hi: [4], dir: "col", src: "출처: SCF 회사소개서 (2026.07)" });
  const rx = L + lw + 0.2, rw = CW - lw - 0.2;
  bigText(s, rx, 1.82, rw, 0.62, "누적 매출 400억+", 26, RED);
  bigText(s, rx, 2.42, rw, 0.3, "법인 설립 4년", 11, MID);
  const bw = (rw - 0.1) / 2;
  [["자체 브랜드 9개", "카츠쇼신, 크래킹커피\n어슬, 이관복명장냉면 등", RED], ["인큐베이팅·운영 9개", "담솥, 까몬, 석문어\n더타코부스 등", NAVY]].forEach((b, i) => {
    const x = rx + i * (bw + 0.1);
    headerBox(s, x, 2.85, bw, 0.4, b[0], b[2], 11.5);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 3.25, w: bw, h: 1.0, fill: { color: GRAY }, line: { color: b[2], width: 1 } });
    bigText(s, x, 3.25, bw, 1.0, b[1], 10.5, BLACK);
  });
  subhead(s, "SCF 성장 순서", L, 4.75, CW);
  const st = [["2023", "타사 브랜드 매장 8개"], ["2024", "자체 브랜드 런칭"], ["2025", "인수, 인큐베이팅 확대"], ["2026", "직영 50개, 교육·컨설팅 법인"]];
  const sw = CW / 4;
  st.forEach((v, i) => chevron(s, L + i * sw, 5.1, sw + (i < 3 ? 0.05 : 0), 0.5, v[0] + "  " + v[1], 10.5, i === 3 ? RED : NAVY));
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.72, w: CW, h: 0.6, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, 5.72, CW, 0.6, "판교아브뉴프랑 한 상업시설에 여러 브랜드를 모아 운영: 아모제 컨세션 사업장에 그대로 옮길 수 있는 구조", 11.5, NAVY);
  banner(s, "남의 브랜드 운영 → 노하우 → 자사 브랜드");
}
function pageMega2(title) {
  const s = newSlide(title, "사용자 결정(2026-12-17): 시범 운영으로 보고. 판단: 메가프랜차이지 조사(2026-12-17) 권고. 자체 브랜드를 본선으로 두고, 가맹 브랜드 운영은 컨세션 입찰 앵커용 1~2개 시범으로 한정. 미국에서 자체 브랜드를 낸 가맹점 사업자는 작게 머물거나 분사한 사례가 많음(DRH Bagger Dave's 분사, Meritage Morning Belle 5개). 국내 외식 가맹점 차액가맹금은 매출 대비 4.4%(공정위 2025년도 가맹사업 현황). 미국 FRANdata 2025 Multi-Brand 50 기준 상위 10곳 중 4곳이 특수상권 운영사(Love's 4위 799개, Pilot 6위 669개, AAFES 9위 480개, Aramark 10위 474개). 가맹 브랜드 매장 2016 → 2025: HMSHost 396 → 181, Sodexo 389 → 267, Aramark 553 → 474, Love's 216 → 799. 공항 운영사는 로컬 맛집과 자체 브랜드로 이동 중. 컨세션사업자 가맹운영 조사 2026-12-17. 경업금지 조항 때문에 자체 브랜드와 카테고리가 겹치는 가맹 브랜드는 피함.");
  headline(s, "가맹 브랜드 운영은 노하우와 입찰 실적을 빨리 얻지만 로열티와 경업금지 부담이 있으므로, 자체 브랜드를 본선으로 두고 가맹 운영은 컨세션 앵커 1~2개로 시범 운영해야 함");
  const tw = (CW - 0.15) / 2;
  headerBox(s, L, 1.8, tw, 0.45, "본선: 자체 브랜드 (퓨처랩)", RED, 12.5);
  textBox(s, L, 2.25, tw, 1.1, [{ t: "창희옥, 퓨전양식, 퓨전일식 1호점", b: true, s: 11, after: 2 }, { t: "브랜드 자산, 표준 손익 모델로 검증", b: true, s: 11 }], { border: RED, valign: "middle" });
  headerBox(s, L + tw + 0.15, 1.8, tw, 0.45, "보조: 가맹 브랜드 운영 (시범)", NAVY, 12.5);
  textBox(s, L + tw + 0.15, 2.25, tw, 1.1, [{ t: "컨세션 입찰 앵커용 1~2개 브랜드", b: true, s: 11, after: 2 }, { t: "가맹점, 운영대행·위탁운영, 인큐베이팅 중 선택", b: true, s: 11, after: 2 }, { t: "운영 노하우를 자체 브랜드 표준화에 이전", b: true, s: 11 }], { border: NAVY, valign: "middle" });
  subhead(s, "가맹 브랜드 선정 기준", L, 3.5, CW);
  const cw = (CW - 0.3) / 3;
  [["유닛 이코노믹스", ["3년 가맹점 순증", "3.3㎡당 매출 상위", "로열티 포함 영업장이익 10% 유지"]],
   ["컨세션 적합성", ["특수상권 출점 허용", "20평 이하 운영 가능", "본부 물류로 운영 (CK 불필요)"]],
   ["운영 시스템 성숙도", ["가맹점 50개 이상, SV·교육 체계", "자체 브랜드와 카테고리 비중복", "경업금지 조항 확인"]]].forEach((c, i) => {
    const x = L + i * (cw + 0.15);
    headerBox(s, x, 3.85, cw, 0.42, c[0], NAVY, 12);
    textBox(s, x, 4.27, cw, 1.4, c[1].map(t => ({ t, b: true, s: 10.5, after: 3 })), { border: NAVY, valign: "middle" });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.8, w: CW, h: 0.5, fill: { color: GRAY }, line: { color: GRAY } });
  bigText(s, L, 5.8, CW, 0.5, "미국 다브랜드 가맹점 사업자 상위 10곳 중 4곳이 휴게소·군 기지·급식 운영사 (Aramark 474개)   |   공항 운영사는 로컬 맛집·자체 브랜드로 이동 (HMSHost 가맹 매장 396 → 181개)", 10, MID);
  banner(s, "자체 브랜드 본선, 가맹 운영은 컨세션 앵커 시범");
}

// ==================== 투자와 수익 (사용자 목표, 2026-12-17) ====================
function pageInvest(title) {
  const s = newSlide(title, "투자비와 목표 매출, 순이익은 사용자 지시(2026-12-17). 파일럿샵: 보증금 1.5억, 권리금 1.5억, 인테리어 1.5억, 주방설비 3천만, 기타공사 2천만 = 5억, 월매출 1.2억, 월 순이익 1,500만(12.5%). 모델샵: 보증금 1억, 권리금 1억, 인테리어 6천만, 주방설비 2천만, 기타공사 2천만 = 3억, 월매출 1억, 월 순이익 1,000만(10%). 회수 기간 = 투자비 ÷ 월 순이익, 괄호는 보증금을 뺀 회수 대상 기준(판단). 참고: 비교 프랜차이즈 가맹점 평균 월매출은 2천만~5천만원대(정보공개서 집계)로, 목표 매출은 핫플레이스 랜드마크 규모 매장 기준.");
  headline(s, "모델샵은 투자 3억원에 연 투자수익률 40%로 파일럿샵 36%보다 높으므로, 1호점은 브랜드를 알리는 랜드마크로, 모델샵은 확장 기준 매장으로 나눠 목표를 관리해야 함");
  const cw = (CW - 0.15) / 2;
  const shops = [
    ["파일럿샵 (플래그십 스토어)", RED, "5억", [["보증금", 1.5], ["권리금", 1.5], ["인테리어", 1.5], ["주방설비", 0.3], ["기타공사", 0.2]], "1.2억", "1,500만", "12.5%", "33개월 (보증금 제외 23개월)", "36%"],
    ["모델샵 (확장 기준 매장)", NAVY, "3억", [["보증금", 1.0], ["권리금", 1.0], ["인테리어", 0.6], ["주방설비", 0.2], ["기타공사", 0.2]], "1억", "1,000만", "10%", "30개월 (보증금 제외 20개월)", "40%"],
  ];
  shops.forEach((sh, i) => {
    const x = L + i * (cw + 0.15);
    headerBox(s, x, 1.8, cw, 0.45, sh[0], sh[1], 13.5);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.25, w: cw, h: 4.1, fill: { color: WHITE }, line: { color: sh[1], width: 1.25 } });
    bigText(s, x, 2.32, 1.6, 0.6, "투자", 12, MID);
    bigText(s, x + 1.2, 2.3, cw - 1.3, 0.62, sh[2], 30, sh[1]);
    const bx = x + 0.15, bwid = cw - 0.3, tot = sh[3].reduce((a, b) => a + b[1], 0);
    let cx = bx;
    const cols = ["1F3864", "2F5597", "8EA9DB", "BFBFBF", "D9D9D9"];
    sh[3].forEach((p, k) => {
      const w = bwid * p[1] / tot;
      s.addShape(pres.shapes.RECTANGLE, { x: cx, y: 3.0, w, h: 0.42, fill: { color: cols[k] }, line: { color: WHITE, width: 0.5 } });
      if (w > 0.55) { bigText(s, cx, 3.0, w, 0.42, p[1] >= 1 ? p[1] + "억" : Math.round(p[1] * 10) + "천만", 9.5, k < 2 ? WHITE : BLACK); bigText(s, cx, 3.44, w, 0.26, p[0], 8.5, BLACK); }
      cx += w;
    });
    bigText(s, x + 0.15, 3.44, cw - 0.3, 0.26, "", 8, MID);
    bigText(s, x + 0.15, 3.7, cw - 0.3, 0.25, "기타: " + sh[3].filter(p => p[1] < 0.5).map(p => p[0] + " " + Math.round(p[1] * 10) + "천만").join(", "), 8.5, MID);
    [["월매출", sh[4]], ["월 순이익", sh[5]], ["순이익률", sh[6]]].forEach((m, k) => {
      const mw = (cw - 0.4) / 3, mx = x + 0.15 + k * (mw + 0.05);
      s.addShape(pres.shapes.RECTANGLE, { x: mx, y: 4.0, w: mw, h: 1.15, fill: { color: GRAY }, line: { color: GRAY } });
      bigText(s, mx, 4.03, mw, 0.32, m[0], 10.5, MID);
      bigText(s, mx, 4.35, mw, 0.7, m[1], 22, k === 1 ? RED : NAVY);
    });
    bigText(s, x, 5.2, cw, 0.28, "투자 회수", 10.5, MID);
    bigText(s, x, 5.46, cw, 0.45, sh[7], 15, sh[1]);
    bigText(s, x, 5.93, cw, 0.32, "연 투자수익률 " + sh[8] + "   |   순이익은 영업장이익 기준", 10.5, BLACK);
  });
  banner(s, "파일럿샵 5억·월 1,500만, 모델샵 3억·월 1,000만 목표");
}

// ==================== 월 손익 구조 (표준 손익 모델 대비 목표) ====================
function pagePL(title) {
  const s = newSlide(title, "목표 월매출과 순이익은 사용자 지시(2026-12-17). 비율은 아모제 표준 손익 모델(원가+인건비 60%, 제경비 10%, GOP 30%, 임대료 등 20%, 영업장이익 10%), 원가 35%와 인건비 25% 배분은 판단. 파일럿샵 목표 순이익률 12.5%는 표준보다 2.5%p 높아, 임대료 등을 17.5% 이하로 잡거나 원가·인건비를 57.5%로 낮춰야 함(계산).");
  headline(s, "파일럿샵 순이익 목표 12.5%는 표준 손익 모델 10%보다 높으므로, 임대료 등을 17.5% 이하로 잡거나 원가와 인건비를 57.5%로 낮추는 설계가 필요함");
  const rows = [["원가 (가정)", 0.35], ["인건비 (가정)", 0.25], ["제경비", 0.10], ["GOP", 0.30], ["임대료 등", 0.20], ["영업장이익 (표준)", 0.10]];
  const sales = [["파일럿샵", 12000], ["모델샵", 10000]];
  const lw = 6.4;
  const fmt = v => Math.round(v).toLocaleString("en-US") + "만";
  const tbl = [["항목 (월)", "표준 비율", ...sales.map(b => b[0])], ["매출 (목표)", "100%", ...sales.map(b => fmt(b[1]))]];
  rows.forEach(r => tbl.push([r[0], Math.round(r[1] * 100) + "%", ...sales.map(b => fmt(b[1] * r[1]))]));
  tbl.push([{ t: "순이익 (목표)", c: RED }, { t: "12.5% / 10%", c: RED }, { t: "1,500만", c: RED }, { t: "1,000만", c: RED }]);
  table(s, tbl.map((r, k) => k === 5 || k === 7 ? r.map(c => typeof c === "string" ? { t: c, c: NAVY } : c) : r), L, 1.85, lw, [1.75, 1.25, 1.7, 1.7], { fontSize: 11, headSize: 11, rowH: [0.4, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44, 0.48] });
  const rx = L + lw + 0.2, rw = CW - lw - 0.2;
  bigText(s, rx, 1.85, rw, 0.35, "표준 손익 모델 구성", 12, BLACK);
  s.addChart(pres.charts.DOUGHNUT, [{ name: "표준", labels: ["원가", "인건비", "제경비", "임대료 등", "영업장이익"], values: [35, 25, 10, 20, 10] }], {
    x: rx, y: 2.2, w: rw, h: 2.9, holeSize: 55, chartColors: ["1F3864", "8EA9DB", "BFBFBF", "A6A6A6", "C00000"],
    showLegend: true, legendPos: "b", legendFontFace: F, legendFontSize: 9, showPercent: true, dataLabelFontFace: F, dataLabelFontSize: 9, dataLabelColor: "FFFFFF", dataLabelFontBold: true,
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.9, w: CW, h: 0.45, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, 5.9, CW, 0.45, "파일럿샵 1,500만 = 표준 1,200만 + 300만: 임대료 등 2,100만 이하 또는 원가·인건비 6,900만 이하", 11, NAVY);
  banner(s, "파일럿샵은 임대료와 원가에서 2.5%p 더 남겨야 함");
}

function pageType(title) {
  const s = newSlide(title, "구조는 사용자 작성 사업전개 전략안의 Type 이원화(A: 핫플레이스·특수상권 직영, B: 오피스·주거 표준 유닛)를 적용. 창희옥 1호점 안국·북촌·성수 핫플레이스 + 오피스 복합상권(사용자 확정 2026-12-17). 운영대행·위탁운영(반가맹)은 직영과 가맹 사이의 운영 형태.");
  headline(s, "1호점은 핫플레이스에서 브랜드를 알리고 확장 매장은 오피스·주거·컨세션에서 손익을 내야 하므로, 브랜드마다 랜드마크형과 표준 유닛형을 나눠 설계해야 함");
  const cw = (CW - 0.15) / 2;
  [["A Type: 랜드마크 1호점", RED, [["역할", "브랜드 인지, 줄 서는 장면, 사진·영상 확산"], ["상권", "핫플레이스, 특수상권 (백화점·몰)"], ["운영", "퓨처랩 직영"], ["메뉴", "Star 메뉴 + 저녁 메뉴·주류 강화"]]],
   ["B Type: 표준 유닛", NAVY, [["역할", "같은 맛과 손익 재현, 다점포 확장"], ["상권", "오피스·주거, 컨세션 사업장"], ["운영", "백화점 → 컨세션 → 로드샵 → 가맹"], ["메뉴", "점심 1인 메뉴 중심, 1팩 제품"]]]].forEach((t, i) => {
    const x = L + i * (cw + 0.15);
    headerBox(s, x, 1.85, cw, 0.5, t[0], t[1], 14);
    t[2].forEach((r, k) => {
      const y = 2.4 + k * 0.62;
      headerBox(s, x, y, 1.1, 0.57, r[0], "7F7F7F", 11);
      s.addShape(pres.shapes.RECTANGLE, { x: x + 1.15, y, w: cw - 1.15, h: 0.57, fill: { color: GRAY }, line: { color: GRAY } });
      bigText(s, x + 1.15, y, cw - 1.15, 0.57, r[1], 11, BLACK);
    });
  });
  subhead(s, "브랜드별 적용", L, 4.95, CW);
  const bw = (CW - 0.3) / 3;
  [["창희옥", "A: 안국·북촌·성수 1호점", "B: 오피스 1인 찌개, 컨세션 정식"], ["퓨전양식", "A: 주거·대학가 1호점", "B: 1인 팬 피자 + 파스타 단품"], ["퓨전일식", "A: 대학가·번화가 1호점", "B: 카레, 함박 1인 단품"]].forEach((b, i) => {
    const x = L + i * (bw + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 5.3, w: bw, h: 1.05, fill: { color: WHITE }, line: { color: NAVY, width: 1 } });
    bigText(s, x, 5.33, bw, 0.32, b[0], 12.5, NAVY);
    bigText(s, x, 5.65, bw, 0.3, b[1], 10, RED);
    bigText(s, x, 5.97, bw, 0.3, b[2], 10, BLACK);
  });
  banner(s, "A는 랜드마크, B는 표준 유닛으로 손익 재현");
}


// ==================== 1호점 매출 목표 산식 (상무 관점 검토 반영, 2026-12-17) ====================
function pageSalesBasis(title) {
  const s = newSlide(title, "월매출 1.2억·1억, 객단가는 사용자 확정(2026-12-17). 면적은 사용자 확인(2026-12-18): 한식 플래그십 스토어(파일럿샵) 30~40평대, 모델샵 20평대. 양식 플래그십 40~50평대, 모델샵 20~30평대. 퓨전일식 면적은 받지 못해 한식 기준을 가정으로 둠. 계산은 가운데 값(한식·일식 40평, 양식 50평, 모델샵 한식 25평·양식 30평) 기준. 일 객수 = 1.2억 ÷ 객단가 ÷ 30일(계산). 좌석은 평당 1.2석을 가정한 계산용 값(40평 48석, 50평 60석)이고 좌석 수는 1월 점포 후보와 함께 확정. 회전 = 일 객수 ÷ 좌석 수(반올림 전 객수 기준). 외식 가맹점 평균은 공정위 2025년도 가맹사업 현황의 2024 평균 연매출 3억 5,100만원 ÷ 12(계산). 비교군 상단은 정보공개서 집계값(롤링파스타 30평 월 5,866만원). SCF 직영 매장당 평균 월 1억원 이상은 회사 발표를 인용한 보도(2024-04-19) 값으로 그래프에는 1억으로 표시. 김치찌개 비교군 3.3㎡당 연매출 1,420만~2,870만원은 집계 월매출 × 12 ÷ 기준면적(10~20평)으로 낸 계산값(공시값 아님). 모델샵 면적 효율(계산): 한식 25평 4,800만원, 양식 30평 4,000만원. 같은 규모에서 월 1억대를 파는 실재 매장 사례는 구두 준비 필요.");
  headline(s, "월매출 1.2억원은 40~50평에서 3.3㎡당 연 2,880만~3,600만원으로 비교군 상단 이상의 효율이므로, 하루 290~360명을 받는 좌석과 회전을 점포 계약 전에 설계해야 함");
  const lw = 4.7;
  barChart(s, L, 1.8, lw, 3.75, { title: "월매출 비교 (만원)", labels: ["외식 가맹점 평균", "비교군 상단 (30평)", "SCF 직영 평균 (회사 발표)", "모델샵 목표", "파일럿샵 목표"], values: [2925, 5866, 10000, 10000, 12000], hi: [4], dir: "col", src: "출처: 공정위 2025 가맹사업 현황(2024 평균), 정보공개서 집계, SCF는 1억 이상(2024.04 보도)" });
  const rx = L + lw + 0.2, rw = CW - lw - 0.2, c0 = 1.45, cc = (rw - c0) / 3;
  subhead(s, "브랜드별 면적, 일 객수, 좌석 회전 (계산)", rx, 1.8, rw);
  table(s, [
    ["항목", "창희옥", "퓨전양식", "퓨전일식"],
    ["객단가", "13,000원", "11,000원", "14,000원"],
    [{ t: "일 객수", c: RED }, { t: "308명", c: RED }, { t: "364명", c: RED }, { t: "286명", c: RED }],
    ["플래그십 면적", "30~40평대", "40~50평대", "30~40평대 (가정)"],
    ["좌석 (평당 1.2석 가정)", "48석", "60석", "48석"],
    [{ t: "필요 회전", c: RED }, { t: "6.4회전", c: RED }, { t: "6.1회전", c: RED }, { t: "6.0회전", c: RED }],
    ["모델샵 면적", "20평대", "20~30평대", "20평대 (가정)"],
  ], rx, 2.22, rw, [c0, cc, cc, cc], { fontSize: 10.5, rowH: 0.42 });
  bigText(s, rx, 5.2, rw, 0.36, "일 객수 = 월매출 1.2억 ÷ 객단가 ÷ 30일   |   좌석은 40평, 50평 기준", 9.5, MID);
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.7, w: CW, h: 0.62, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, 5.7, CW, 0.62, "면적 효율 (계산): 창희옥 40평 3.3㎡당 연 3,600만원, 퓨전양식 50평 2,880만원   |   김치찌개 비교군 상단 2,870만원", 11, NAVY);
  banner(s, "월 1.2억은 하루 6회전 안팎, 줄 서는 매장이 전제");
}

// ==================== 2027 투자와 자금 계획 ====================
function pageFund(title) {
  const s = newSlide(title, "투자 구성은 사용자 지시(2026-12-17) 파일럿샵 5억 × 3곳(계산). 분기 배분은 오픈 2개월 전 계약 기준(계산): 창희옥 3~4월 오픈, 퓨전양식 5~6월, 퓨전일식 8~9월. 2027 매장 손익은 운영 20개월 합(창희옥 4월부터 9개월, 퓨전양식 6월부터 7개월, 퓨전일식 9월부터 4개월, 계산). 매출 20% 미달은 원가 35%만 변동비로 보고 인건비, 제경비, 임대료 등은 목표 매출 기준 금액으로 고정한 계산. 오픈 초기 매출 상승 기간은 반영하지 않음. 감가상각이 표준 손익 모델의 임대료 등 20%에 들어가는지는 경영기획실 확인 사항. 본사 인건비는 2027 인력·인건비 계획 반영 여부 확인 필요.");
  headline(s, "1호점 3곳 투자 15억원 중 보증금 4.5억원은 회수되고 손익에는 매장 손익, 감가상각, 본사비가 잡히므로, 2027 자금 소요와 영업이익 영향을 나눠 1월에 승인받아야 함");
  const lw = 5.6, rx = L + lw + 0.2, rw = CW - lw - 0.2;
  subhead(s, "2027 투자 구성 (파일럿샵 5억 × 3곳)", L, 1.8, lw);
  table(s, [
    ["구분", "금액", "성격"],
    ["보증금", "4.5억", "계약 종료 시 회수"],
    ["권리금", "4.5억", "양도 시 일부 회수"],
    ["인테리어·주방설비·기타공사", "6억", "감가상각 대상"],
    [{ t: "합계", c: RED }, { t: "15억", c: RED }, { t: "추가 출점은 판정 통과 뒤 별도 투자 심의", c: RED }],
  ], L, 2.22, lw, [2.3, 0.9, 2.4], { fontSize: 10.5, rowH: 0.44 });
  subhead(s, "분기별 집행 (오픈 2개월 전 계약 기준)", rx, 1.8, rw);
  const tw = (rw - 0.2) / 3;
  [["1분기", "5억", "창희옥"], ["2분기", "5억", "퓨전양식"], ["3분기", "5억", "퓨전일식"]].forEach((q, i) => {
    const x = rx + i * (tw + 0.1);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.22, w: tw, h: 1.72, fill: { color: GRAY }, line: { color: "BFBFBF" } });
    bigText(s, x, 2.26, tw, 0.36, q[0], 12, MID);
    bigText(s, x, 2.62, tw, 0.8, q[1], 28, i === 0 ? RED : NAVY);
    bigText(s, x, 3.44, tw, 0.42, q[2], 12, BLACK);
  });
  bigText(s, rx, 3.98, rw, 0.44, "오픈 4, 6, 9월 기준. 3, 5, 8월에 열면 1분기 10억, 2분기 5억 (계산)", 9.5, MID);
  subhead(s, "2027 매장 손익 영향 (운영 20개월 합, 계산)", L, 4.52, CW);
  table(s, [
    ["구분", "목표 달성", "표준 손익 모델 (10%)", "매출 20% 미달"],
    ["점포당 월 손익", "1,500만", "1,200만", { t: "△360만", c: RED }],
    ["2027 매장 손익", { t: "+3억", c: NAVY }, { t: "+2.4억", c: NAVY }, { t: "△0.72억", c: RED }],
  ], L, 4.94, CW, [2.4, (CW - 2.4) / 3, (CW - 2.4) / 3, (CW - 2.4) / 3], { fontSize: 11, rowH: 0.36 });
  bigText(s, L, 6.04, CW, 0.3, "감가상각이 표준 손익 모델 밖이면 2027년 △0.67억 추가 (시설 6억, 5년 정액 가정, 계산)   |   본사 인건비와 오픈 전 비용은 1월 확정", 9.5, MID);
  banner(s, "자금은 분기별 5억, 매장 손익 영향은 영업이익 50억의 △1.4%~+6%");
}

// ==================== 퓨처랩 조직도 (사업전략안 6장 형식) ====================
function pageOrgChart(title) {
  const s = newSlide(title, "형식은 사용자 작성 '외식 프랜차이즈 사업전략안' 19쪽 가맹본부 조직도. 인원과 시기는 사용자 확정(2026-12-07): 메뉴 개발자 2명(한식·일식, 양식·패스트캐주얼), 운영팀장, 주방관리, 바이럴 마케팅 각 1명, 디자인 외주 뒤 채용, 상권 개발·가맹 영업은 가맹 전개 시 1명. 협업 조직은 2027 경영계획 기준(통합구매 경영기획실 구매팀, 위생·외부 제조업체 검수 컨세션본부 퀄리티실).");
  headline(s, "브랜드 3개를 3~9월에 순차로 열려면 메뉴 개발, 직영 운영, 마케팅 핵심 인력부터 갖춰야 하므로, 메뉴 개발자 2명을 1월에, 운영·마케팅 인력을 1~2월에 채용해야 함");
  const top = 1.78, mainW = 6.75, colW = (mainW - 0.25) / 6;
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: top, w: mainW, h: 0.38, fill: { color: "000000" }, line: { color: "000000" } });
  bigText(s, L, top, mainW, 0.38, "퓨처랩 (사업부장)", 12.5, WHITE);
  const cx = L + mainW + 0.1, cW = CW - mainW - 0.1;
  s.addShape(pres.shapes.RECTANGLE, { x: cx, y: top, w: cW, h: 0.38, fill: { color: "F4B183" }, line: { color: "F4B183" } });
  bigText(s, cx, top, cW, 0.38, "협업 조직", 12, BLACK);
  const cols = [
    ["메뉴 개발", "한식·일식 1명\n양식 1명", "1월 채용", ["대표 메뉴 개발", "표준 레시피", "원가율 체크", "1팩 제품 개발"], ["메뉴개발", "조리교육"]],
    ["직영 운영", "운영팀장 1명\n주방관리 1명", "1~2월 채용", ["점포 계약", "오픈 세팅, QSC", "손익 (BEP)", "점장 교육"], ["직영운영", "QSC관리"]],
    ["점장·주방", "브랜드별\n각 1명", "오픈 2개월 전", ["매장 운영", "데일리체크표", "가중목 관리", "직원 교육"], ["매장운영", "인력관리"]],
    ["마케팅", "바이럴 1명", "2월 채용", ["오픈 전 시딩", "리뷰 관리", "인플루언서", "지표 분석"], ["바이럴", "브랜드홍보"]],
    ["디자인", "외주 → 채용", "1월 착수", ["BI, SI", "인테리어 기준", "메뉴판, 홍보물", "현장 감리"], ["브랜딩", "공간디자인"]],
    ["점포개발", "가맹 전개 시\n1명", "직영 1년 뒤", ["상권 분석", "점주 상담", "가맹 계약", "정보공개서"], ["점포개발", "가맹영업"]],
  ];
  cols.forEach((c, i) => {
    const x = L + i * (colW + 0.05);
    const later = i === 5;
    headerBox(s, x, top + 0.48, colW, 0.38, c[0], later ? "7F7F7F" : "404040", 11);
    s.addShape(pres.shapes.RECTANGLE, { x, y: top + 0.92, w: colW, h: 0.55, fill: { color: later ? "D9D9D9" : "FFFF00" }, line: { color: RED, width: 1 } });
    bigText(s, x, top + 0.92, colW, 0.55, c[1], 9.5, RED);
    bigText(s, x, top + 1.5, colW, 0.26, c[2], 9, later ? MID : RED);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: top + 1.82, w: colW, h: 1.35, fill: { color: WHITE }, line: { color: "7F7F7F", width: 0.75 }, rectRadius: 0.08 });
    textBox(s, x, top + 1.82, colW, 1.35, c[3].map(t => ({ t, b: true, s: 9, after: 1 })), { valign: "middle", margin: [2, 3, 2, 3] });
    chevron(s, x, top + 3.32, colW + 0.03, 0.42, c[4].join(", "), 8.5, later ? "A6A6A6" : NAVY);
  });
  [["경영기획실 구매팀", "통합구매, 1팩 업체 발굴"], ["컨세션본부 퀄리티실", "위생 점검, OEM 검수"], ["경영기획실", "점포 계약, 투자 승인"], ["경영지원", "재무, 인사"], ["컨세션사업본부", "모델샵 뒤 컨세션 출점·운영"]].forEach((c, i) => {
    const y = top + 0.48 + i * 0.66;
    headerBox(s, cx, y, cW, 0.3, c[0], "C55A11", 10);
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: y + 0.3, w: cW, h: 0.32, fill: { color: WHITE }, line: { color: "C55A11", width: 0.75 } });
    bigText(s, cx, y + 0.3, cW, 0.32, c[1], 9.5, BLACK);
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.68, w: CW, h: 0.62, fill: { color: GRAY }, line: { color: GRAY } });
  bigText(s, L, 5.68, CW, 0.62, "2027년 2월까지 사업부장 포함 6명, 디자인 외주   |   점장·주방은 브랜드 오픈 2개월 전   |   점포개발·가맹영업은 직영 1년 운영 뒤", 10.5, NAVY);
  banner(s, "메뉴 개발 1월, 운영·마케팅 1~2월 채용");
}

// ==================== 업무분장표 (사업전략안 6장 형식) ====================
function pageDuties(title) {
  const s = newSlide(title, "형식은 사용자 작성 '외식 프랜차이즈 사업전략안' 20쪽 본부 부서별 업무 분장. 내용은 퓨처랩 직무 기준(메뉴 개발, 직영 운영, 마케팅, 디자인, 사업기획, 점포개발). 1팩 제품 개발은 사용자 지시(2026-12-17), 월별 실행목표·데일리체크표·메뉴엔지니어링표·가중목은 회장 임원 교육 자료.");
  headline(s, "소수 인원으로 브랜드 3개를 순차로 열므로, 직무마다 업무를 처음부터 명확히 나눠 책임이 겹치거나 빠지지 않게 해야 함");
  const half = (CW - 0.2) / 2;
  const left = [
    ["메뉴\n개발", "메뉴개발\n조리교육\n1팩 개발", ["대표 메뉴 개발, 기존 메뉴 리뉴얼", "표준 레시피, 조리 매뉴얼 확립", "원가율 수시 체크 (구매팀 협업)", "1팩 제품 개발, 사업부 히트메뉴 지원"]],
    ["직영\n운영", "직영관리\n오픈교육\nQSC", ["상권 선정, 점포 계약 (경영기획실 협업)", "신규 매장 오픈 세팅, 오픈 교육", "QSC 점검, 손익 (BEP) 집계", "월별 실행목표, 데일리체크표 관리"]],
    ["점장\n주방", "매장운영\n인력관리", ["가중목 설정, 메뉴엔지니어링표 작성", "업셀링 교육, 직원 채용과 교육", "발주, 재고, 표준 레시피 준수", "위생 점검 (퀄리티실 기준)"]],
  ];
  const right = [
    ["사업\n기획", "사업기획\n협력제휴", ["사업 계획, 검증 지표 기준 (판정은 경영기획실)", "1월 창희옥 시제품 주관", "협력업체 발굴, 가맹 브랜드 시범 협의", "유관 조직 협의 (컨세션사업본부 등)"]],
    ["마케팅", "바이럴\n리뷰관리", ["오픈 전 Star 메뉴 촬영, SNS 시딩", "네이버 플레이스, 카카오맵 리뷰 관리", "인플루언서, 체험단 (중간 판정 뒤)", "리뷰, 재방문, 대기시간 지표 분석"]],
    ["디자인\n점포개발", "브랜딩\n공간디자인\n상권분석", ["BI, SI 개발, 인테리어·간판·VMD 기준", "메뉴판, 홍보물 편집 디자인", "현장 공사 감리 지원", "가맹 전개 시: 상권 분석, 점주 계약, 정보공개서"]],
  ];
  [[left, L], [right, L + half + 0.2]].forEach(([rows, x0]) => {
    headerBox(s, x0, 1.8, 0.8, 0.36, "팀", "595959", 10.5);
    headerBox(s, x0 + 0.82, 1.8, 1.05, 0.36, "업무분장", "595959", 10.5);
    headerBox(s, x0 + 1.89, 1.8, half - 1.89, 0.36, "퓨처랩", "595959", 10.5);
    rows.forEach((r, k) => {
      const y = 2.2 + k * 1.38;
      s.addShape(pres.shapes.RECTANGLE, { x: x0, y, w: 0.8, h: 1.34, fill: { color: GRAY }, line: { color: "BFBFBF" } });
      bigText(s, x0, y, 0.8, 1.34, r[0], 11, BLACK);
      s.addShape(pres.shapes.RECTANGLE, { x: x0 + 0.82, y, w: 1.05, h: 1.34, fill: { color: WHITE }, line: { color: "BFBFBF" } });
      bigText(s, x0 + 0.82, y, 1.05, 1.34, r[1], 9.5, NAVY);
      s.addShape(pres.shapes.RECTANGLE, { x: x0 + 1.89, y, w: half - 1.89, h: 1.34, fill: { color: WHITE }, line: { color: "BFBFBF" } });
      textBox(s, x0 + 1.89, y, half - 1.89, 1.34, r[2].map(t => ({ t, b: true, s: 9.5, after: 2 })), { valign: "middle", margin: [3, 6, 3, 6] });
    });
  });
  banner(s, "직무별 업무 분장으로 소수 인원 운영 체계 구축");
}

pageWhyNow();
// ---------- 본문 2. 한 장 요약 ----------
{
  const s = newSlide("보고 요지", "1차 3개 브랜드(한식 1, 퓨전양식 1, 퓨전일식 1) 개발 착수와 오픈 시기(한식 3~4월, 퓨전양식 5~6월, 퓨전일식 8~9월)는 2026-12-17 사용자 결정. 퓨전일식 사진은 참고 매장(DEARBROS 오사카) 현장 사진. 확장 순서는 사용자 확인(2026-12-14, 12-16): 로드샵 직영 검증 → 직영 추가·유닛 표준화 → 모델샵 전환 뒤 컨세션 연계 출점 → 직·가맹 다점포 확장(2026-12-17 사용자 지시, 가맹은 직영 1년 운영 이후 정보공개서 등록).");
  headline(s, "2027 경영계획의 이익 우선 원칙에 따라, 퓨처랩은 표준 손익 모델로 검증할 자체 브랜드 3개를 창희옥 3~4월부터 순차 오픈하고 2028년 컨세션에 연계해야 함");
  const cw = (CW - 0.3) / 3, y0 = 1.8;
  [B1, B2, B3].forEach((b, i) => {
    const x = L + i * (cw + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: y0, w: cw, h: 3.95, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 } });
    photo(s, x + 0.08, y0 + 0.08, cw - 0.16, 1.55, b.thumb[0], b.thumb[1]);
    bigText(s, x, y0 + 1.7, cw, 0.4, b.name, 17, NAVY);
    bigText(s, x, y0 + 2.08, cw, 0.28, b.cat, 10, MID);
    bigText(s, x + 0.1, y0 + 2.36, cw - 0.2, 0.42, b.slogan, 10.5, BLACK);
    const rows = [["대표 메뉴", b.kpiMenu], ["객단가", b.kpi[0][1]], ["오픈", b.kpi[1][1]]];
    rows.forEach((r, k) => {
      const yy = y0 + 2.86 + k * 0.34;
      s.addShape(pres.shapes.RECTANGLE, { x: x + 0.1, y: yy, w: 1.0, h: 0.3, fill: { color: NAVY }, line: { color: NAVY } });
      bigText(s, x + 0.1, yy, 1.0, 0.3, r[0], 9.5, WHITE);
      bigText(s, x + 1.15, yy, cw - 1.25, 0.3, r[1], 10.5, k === 2 ? RED : BLACK);
    });
  });
  const ys = 5.88, steps = ["2027 랜드마크 1호점 3곳", "유닛 표준화, 백화점 입점", "2028 컨세션 확장", "로드샵 확장, 가맹 확대"];
  const sw = CW / 4;
  steps.forEach((t, i) => chevron(s, L + i * sw, ys, sw + (i < 3 ? 0.05 : 0), 0.5, t, 10.5, i === 0 ? RED : NAVY));
  banner(s, "3개 브랜드 개발 착수, 본사 인력 5명 채용");
}


// ---------- 본문 1. 2027 경영계획과 퓨처랩 ----------
{
  const s = newSlide("1. 2027 경영계획과 퓨처랩", "출처: '2027년 아모제푸드 경영계획 전략(수정본)', 2026-10-05 작성, 전사 공지. 올림픽 전략은 회장 임원 교육 자료(2026-12-17) 19쪽 정의: 올림픽이 열리는 해부터 4년 중장기 전략. 표준 손익 모델은 같은 자료 17쪽. 5장 역할 분담에서 퓨처랩은 전사 플랫폼(차별화의 원천: 트렌드 분석, 브랜드 개발, 메뉴 개발(히트메뉴 육성 단계), 표준 레시피), 주 담당 목표 1, 2. 통합구매는 경영기획실 구매팀, 전사 위생·오딧과 외부 제조업체 검수는 컨세션본부 퀄리티실. 지표 이름은 경영계획 4장의 선행·후행 지표를 그대로 씀. 저투자 신규 채널 예시(팝업, 위탁운영, 간편식 B2B 납품, 기존 사이트 내 추가 매장)는 범위가 회장 확정 필요로 적혀 있음.");
  headline(s, "경영계획이 퓨처랩을 차별화의 원천인 전사 플랫폼으로 정했으므로, 신규 브랜드 개발과 함께 히트메뉴와 표준 레시피를 사업부에 공급해 목표 1, 2를 받쳐야 함");
  const y0 = 1.82, hw = [1.75, 4.35, 3.63];
  const rows = [
    ["목표 1\n고객가치 변화", ["브랜드마다 핵심 고객 한 문장 정의", "Star 메뉴(시그니처) 1종 집중, 메뉴 수 축소", "사업부 히트메뉴, 표준 레시피 지원"], ["선행: 핵심 메뉴 판매 비중, 메뉴 수(SKU)", "후행: 객수, 객단가, 재방문율"]],
    ["목표 2\n원가·품질 관리", ["브랜드별 표준 레시피 작성", "공통 원재료 통합구매 (경영기획실 구매팀)", "OEM 검수, 위생 점검 (퀄리티실)"], ["선행: 표준 레시피 준수율, 폐기율", "후행: 원가율, 품질 클레임 건수"]],
    ["목표 3\n이익과 저투자 채널", ["파일럿샵은 투자 상한 안에서 출점", "팝업으로 메뉴 사전 검증 (제안)", "마르쉐 키친은 기존 사이트 리뉴얼로 진입"], ["선행: 점포별 월 손익 점검 (월간 결산회의)", "후행: 점포별 영업이익, 영업장이익률"]],
  ];
  const hx = [L, L + hw[0], L + hw[0] + hw[1]];
  [["경영계획 목표", NAVY], ["퓨처랩이 하는 일", NAVY], ["관리 지표 (경영계획 지표)", NAVY]].forEach((h, i) => headerBox(s, hx[i], y0, hw[i], 0.4, h[0], h[1], 11.5));
  rows.forEach((r, k) => {
    const y = y0 + 0.4 + k * 1.06;
    headerBox(s, hx[0], y, hw[0], 1.06, r[0], k === 0 ? RED : "7F7F7F", 11);
    textBox(s, hx[1], y, hw[1], 1.06, r[1].map((t, j) => ({ t, b: true, s: 10, after: 2 })), { border: BLACK, valign: "middle" });
    textBox(s, hx[2], y, hw[2], 1.06, r[2].map(t => ({ t, s: 10, after: 3, c: t.startsWith("선행") ? RED : BLACK })), { border: BLACK, valign: "middle" });
  });
  textBox(s, L, 5.84, CW, 0.5, [{ t: "이익이 매출에 우선: 영업장이익률 10%(표준 손익 모델)에 못 미치면 확장하지 않음. 2027 빌드업 → 2028 확장(올림픽 전략 2028~2031)", c: RED, s: 10.5 }], { border: RED, valign: "middle" });
  banner(s, "퓨처랩은 브랜드 개발과 히트메뉴·표준 레시피로 전사 이익 확보");
}

// ---------- 본문 3. 왜 자체 브랜드인가 ----------
{
  const s = newSlide("2. 왜 자체 브랜드인가", "공항 T2 자사 매장 2곳 손익은 사용자 확인(2026-12-03). 경쟁 동향: 급식 대기업 자체 브랜드 컨세션 진입 모색과 치폴레 백화점 진입은 보도 기준, 공항 T1 피자·파스타 매장 없음은 공식 안내 기준(사업전개 전략안 v10). 해탄 매장 수는 공정위 정보공개서 요약 공시(2025 실적). 상세는 부록 1.");
  headline(s, "아모제는 컨세션 사업장 운영 기반이 있으나 대표 메뉴로 손님을 모으는 자체 브랜드가 없어, 로드샵에서 검증한 브랜드를 자사 사업장과 입찰에 내세워야 함");
  const y0 = 1.85, bw = 3.75, bh = 2.75;
  headerBox(s, L, y0, bw, 0.42, "지금", "7F7F7F", 13);
  textBox(s, L, y0 + 0.42, bw, bh - 0.42, [
    { t: "대표 메뉴로 찾아오는 자체 브랜드 부재", b: true, s: 11.5, after: 6 },
    { t: "컨세션 매장 손익분기를 맞출 대표 메뉴 필요", b: true, s: 11.5, after: 6 },
    { t: "입찰에 내세울 검증된 브랜드 부족", b: true, s: 11.5 },
  ], { border: "7F7F7F", valign: "middle" });
  chevron(s, L + bw + 0.12, y0 + 0.85, 1.95, 1.05, "퓨처랩 (전사 플랫폼)\n브랜드·메뉴 개발, 표준 레시피", 12, RED);
  const rx = L + bw + 2.2;
  headerBox(s, rx, y0, CW - bw - 2.2, 0.42, "목표", NAVY, 13);
  textBox(s, rx, y0 + 0.42, CW - bw - 2.2, bh - 0.42, [
    { t: "로드샵에서 줄 서는 자체 브랜드 3개", b: true, s: 11.5, after: 6 },
    { t: "백화점 입점과 자사 컨세션 사업장 확장", b: true, s: 11.5, after: 6 },
    { t: "컨세션 입찰에 내세울 브랜드 확보", b: true, s: 11.5 },
  ], { border: NAVY, valign: "middle" });
  subhead(s, "시장 신호", L, 4.78, CW);
  const tw = (CW - 0.3) / 3;
  [["60개", "해탄(오징어 불고기), 1호점 3년 만에 60개 매장"], ["0곳", "공항 T1 피자·파스타 매장"], ["39개", "CoCo이찌방야 한국 매장, 일본식 카레 수요 (2025.07)"]].forEach((t, i) => {
    const x = L + i * (tw + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 5.12, w: tw, h: 1.22, fill: { color: GRAY }, line: { color: "BFBFBF" } });
    bigText(s, x, 5.18, tw, 0.6, t[0], 24, i === 0 ? RED : NAVY);
    bigText(s, x + 0.1, 5.78, tw - 0.2, 0.5, t[1], 10, BLACK);
  });
  banner(s, "줄 서는 자체 브랜드로 입찰 경쟁력 확보");
}

{
// ---------- 2. 사업 전개 4단계와 1~3차 검증 (파일럿샵, 모델샵 통합) ----------
{
  const s = newSlide("3. 사업 전개와 역할", "v9의 '파일럿샵에서 모델샵으로'와 '사업 전개 4단계'를 한 장으로 합침. Pilot Shop / Model Shop 구분은 사용자 작성 'F&B 프랜차이즈 사업전개 전략안' 5쪽 개념. 모델샵 전환은 2차 검증 통과 뒤로 통일(빨라야 2028년: 한식 확정 판정 2027년 9월, 확장 매장 개점 뒤 [ ]개월 운영). 전개 순서는 사용자 지시(2026-12-17): 직영 추가와 유닛 표준화 → 모델샵 전환 뒤 컨세션 연계 출점 → 직영·가맹 다점포 확장. 2026-12-07의 '하반기 직영 추가와 컨세션 출점'을 대체함. 컨세션 출점 시기는 모델샵 전환(2차 검증) 뒤라 2028년으로 표기(2026-12-17 사용자 지시). 확장 게이트와 가맹 참고 문구는 2026-12-07 사용자 확인. 검증 시점과 지표는 8장.");
  headline(s, "랜드마크 매장에서 검증한 메뉴와 손익이 다른 매장에서 재현돼야 넓힐 수 있으므로, 유닛 표준화와 백화점 입점, 컨세션 확장, 로드샵 확장, 가맹 확대 순으로 가야 함");
  subhead(s, "사업 전개 5단계와 1~3차 검증");
  const gap = 0.06, w = (CW - gap * 4) / 5, y = 2.12;
  const st = [
    ["1. 랜드마크 브랜드\n(파일럿샵)", "Pilot Shop", "2027, 퓨처랩", ["브랜드별 파일럿샵 1곳", "대표 메뉴와 콘셉트 검증", "매장 조리하며 1팩 제품 개발"]],
    ["2. 유닛 표준화,\n백화점 입점", "", "2027 하반기~, 퓨처랩", ["1차 검증 통과 브랜드부터", "레시피, 매뉴얼, 표준 투자비", "자사 백화점 입점 매장 활용"]],
    ["3. 모델샵 전환,\n컨세션 확장", "Model Shop", "2028, 컨세션사업본부", ["2차 검증 뒤 기준 매장 재편", "자사 컨세션 사업장 출점", "오픈 세팅은 퓨처랩"]],
    ["4. 로드샵 확장", "", "2028 이후, 퓨처랩", ["모델샵 기준 직영 출점", "투자 3억, 월매출 1억 목표", "파일럿샵은 계속 직영"]],
    ["5. 가맹 확대", "", "직영 1년 운영 뒤", ["정보공개서 등록 뒤", "3차 검증 통과 브랜드", "점주 운영 매장 모집"]],
  ];
  st.forEach((v, i) => {
    const x = L + i * (w + gap);
    chevron(s, x, y, w, 0.62, v[0], 10.5, i === 2 ? RED : NAVY);
    const top = v[1] ? [{ t: v[1], c: RED, s: 10.5, after: 2 }] : [];
    textBox(s, x, y + 0.7, w, 1.9, top.concat([{ t: v[2], c: BLUE, s: 9.5, after: 5 }]).concat(v[3].map(t => ({ t, s: 9.5, after: 4 }))), { border: i === 2 ? RED : BLACK, margin: [5, 4, 5, 4], valign: "middle" });
  });
  const gates = [
    ["1차 검증", "시장 반응", "대표 메뉴를 보고 찾아오는 손님 확인", "유닛 표준화, 백화점 입점"],
    ["2차 검증", "운영 재현성", "다른 점장, 상권에서 같은 품질과 손익 재현", "모델샵 전환, 컨세션 확장"],
    ["3차 검증", "확장 사업성", "점주 운영 시 투자금 회수 여부 확인", "가맹 확대"],
  ];
  const gw = 3.11, gg = 0.2, gy = 4.86;
  gates.forEach((g, i) => {
    const x = L + i * (gw + gg);
    headerBox(s, x, gy, 1.0, 1.08, g[0].replace(" ", "\n"), RED, 12);
    textBox(s, x + 1.0, gy, gw - 1.0, 1.08, [{ t: g[1], c: RED, s: 10.5, after: 2 }, { t: g[2], s: 9.5, after: 2 }, { t: "통과 시 → " + g[3], c: BLUE, s: 9.5 }], { border: RED, valign: "middle" });
  });
  note(s, "검증 시점과 지표는 8장. 점주 운영 매장(가맹)은 직영 1년 운영 이후 정보공개서 등록 필요(참고)", 6.0);
  banner(s, "랜드마크 → 백화점 → 컨세션 → 로드샵 → 가맹");
}


}
{
// ---------- 4. 퓨처랩 역할 ----------
{
  const s = newSlide("3. 사업 전개와 역할", "역할 구분은 2026-12-02 확정 사업 방향(퓨처랩: 기획, 파일럿샵, 표준화, 직영 확대와 향후 가맹 / 컨세션사업본부: 컨세션 출점과 운영) 기준. 브랜드 소유권, 레시피 관리 주체, 컨세션 매장 정산 기준 항목은 사용자 지시(2026-12-17)로 이 장에서 뺌. 구매는 2027 경영계획 5장 기준 경영기획실 구매팀, 외부 제조업체 검수는 컨세션본부 퀄리티실. 마르쉐 키친 직영 1호점과 로드샵 확대는 퓨처랩(2026-12-07 사용자 확인), 백화점 시티마르쉐 전환 주관은 확인 필요.");
  headline(s, "퓨처랩은 브랜드 기획, 파일럿샵 운영, 유닛 표준화, 로드샵 직영 확대를 맡고, 컨세션 매장 출점과 운영은 컨세션사업본부가 맡도록 역할을 나눠야 함");
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 1.78, w: CW, h: 0.5, fill: { color: GRAY }, line: { color: NAVY, width: 1 } });
  s.addText([{ text: "퓨처랩 미션   ", options: { color: RED } }, { text: "손님이 대표 메뉴를 보고 찾아오는 브랜드를 만들고, 매장이 늘어도 같은 맛과 서비스를 유지함", options: { color: BLACK } }], { x: L, y: 1.78, w: CW, h: 0.5, fontFace: F, fontSize: 13, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
  subhead(s, "조직별 역할 분담", L, 2.42);
  table(s, [
    ["업무", "퓨처랩", "컨세션사업본부", "경영기획실 (구매팀 포함)"],
    ["브랜드 기획, 메뉴 개발", R("주관"), "컨세션 매장용 메뉴 의견 제시", "-"],
    ["파일럿샵 오픈, 운영", R("주관"), "-", "점포 계약, 투자 승인(경영기획실)"],
    ["유닛 표준화, 레시피, 매뉴얼", R("주관"), "주방·시설 조건 제공, OEM 검수(퀄리티실)", "통합구매, OEM(외부 위탁 생산) 업체 선정(구매팀)"],
    ["직영 확대, 점주 운영 매장", R("주관"), "-", "예산 승인(경영기획실)"],
    ["컨세션 매장 출점, 운영", "브랜드 품질 기준 관리, 초기 공동 운영", R("주관"), "-"],
    ["외부 브랜드 유치(공간임대 입점)", "같은 사업장 같은 카테고리 중복 금지에 따라 협의", R("주관"), "-"],
    ["마르쉐 키친(가제)", R("선개발, 백화점 직영 1호점 운영, 표준화, 오픈 세팅"), "다른 컨세션 매장 리뉴얼, 신규 입점", "백화점 리뉴얼 요청 시"],
  ], L, 2.76, CW, [2.6, 2.45, 2.45, 2.23], { fontSize: 10, headSize: 10.5, rowH: 0.42 });
  banner(s, "퓨처랩과 컨세션사업본부의 역할 분담 확정");
}


}
// ---------- 본문 4. 브랜드 선정 ----------
{
  const s = newSlide("4. 브랜드 선정", "후보 8개와 평가는 사용자 작성 '브랜드 전개 2차' 엑셀(2026-12-17)과 보완 시트. ●는 상, ◐는 중·중상, ○는 하. 노하우와 운영 난이도는 판단, 고객 근거는 3C 고객 분석과 v10 기준. 1차 3개는 사용자 결정(2026-12-17). 상세 표는 부록 2, 3.");
  headline(s, "후보 8개 중 로드샵에서 먼저 검증할 수 있는 한식, 퓨전양식, 퓨전일식을 1차로, 베트남은 2차로 두고, 마르쉐 키친은 백화점 대응용으로 선개발해야 함");
  const fx = L, fw = 3.3, y0 = 1.9;
  [["후보 8개", "한식 3, 양식 3, 기타 2", 3.3, "7F7F7F"], ["7개 브랜드", "피자&파스타 → 퓨전양식 통합", 2.8, NAVY], ["1차 3개", "창희옥, 퓨전양식, 퓨전일식", 2.3, RED]].forEach((f, i) => {
    const w = f[2], x = fx + (fw - w) / 2, y = y0 + i * 1.45;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.75, fill: { color: f[3] }, line: { color: f[3] } });
    bigText(s, x, y, w, 0.75, f[0], 16, WHITE);
    bigText(s, fx, y + 0.78, fw, 0.3, f[1], 10, BLACK);
    if (i < 2) bigText(s, fx, y + 1.08, fw, 0.3, "▼", 12, MID);
  });
  const tx = L + 3.55, tw = CW - 3.55;
  const P = (t) => ({ t, c: RED });
  table(s, [
    ["브랜드", "노하우", "고객 근거", "로드샵 검증", "운영 부담", "판정"],
    [P("창희옥"), "●", "●", "●", "◐", P("1차 3~4월")],
    [P("퓨전양식"), "◐", "◐", "●", "◐", P("1차 5~6월")],
    [P("퓨전일식"), "◐", "◐", "●", "◐", P("1차 8~9월")],
    ["마르쉐 키친", "◐", "◐", "○", "●", "선개발"],
    ["베트남 캐주얼", "●", "●", "◐", "◐", "2차"],
    ["온기정", "◐", "◐", "○", "◐", "별도 트랙"],
    ["이북삼계탕", "○", "○", "○", "◐", "3차 검토"],
  ], tx, 1.9, tw, [1.45, 0.85, 0.95, 1.0, 0.95, tw - 5.2], { fontSize: 11, rowH: 0.48 });
  bigText(s, tx, 5.8, tw, 0.28, "● 상  ◐ 중  ○ 하 (작성자 판단). 운영 부담은 ●가 가벼움. 베트남은 창희옥과 점심 1인 국물 수요가 겹쳐 2차", 9, MID);
  banner(s, "1차 3개, 2차 1개, 선개발 1개, 별도·3차 검토 2개");
}

{
// ---------- 7. 브랜드 포트폴리오 ----------
{
  const s = newSlide("4. 브랜드 선정", "사용자 작성 '브랜드 전개 2차 보완' 엑셀(2026-12-17)과 같은 날 사용자 결정 반영: 1차 창희옥(3~4월), 퓨전양식(디트로이트 피자 + 파스타 + 함박, 엑셀의 피자&파스타 통합, 5~6월), 퓨전일식(즉석 오믈렛 + 철판볶음 카레, 스프 카레, 8~9월). 2차 베트남 캐주얼. 마르쉐 키친은 선개발(백화점 리뉴얼 요청 시 직영 1호점). 온기정은 자문밖 리뉴얼 별도 트랙, 이북삼계탕은 3차 검토. 객단가, 상권, 고객은 엑셀 원문, 퓨전양식 고객(평일 1~2인, 주말 가족)과 퓨전일식 상권(대학가, 번화가)은 브랜드 사업계획 덱 판단. 2026-12-04 포트폴리오(오므토 등)를 대체함.");
  headline(s, "엑셀 후보 8개 중 로드샵에서 검증할 한식, 퓨전양식, 퓨전일식 3개를 1차로 열고, 베트남은 2차, 마르쉐 키친은 백화점 대응용 선개발로 나눠야 함");
  table(s, [
    ["카테고리", "브랜드, 콘셉트", "출점, 상권", "고객, TPO", "객단가", "순서"],
    ["한식", "창희옥: 돼지김치찌개 + 돼지김치구이, 오징어 불고기", "로드샵, 안국·북촌·성수 (핫플레이스+오피스)", "30~50대 직장인, 점심 식사·저녁 반주", "13,000원", R("1차 (2027 3~4월)")],
    ["퓨전양식", "1인 디트로이트 팬 피자, 함박, 목살 스테이크, 파스타", "로드샵, 주거·대학가", "평일 1~2인, 주말 가족", "11,000원", R("1차 (2027 5~6월)")],
    ["퓨전일식", "즉석 몬스터 오믈렛, 철판볶음 카레, 스프 카레", "로드샵, 대학가·번화가", "20~30대 직장인, 커플, 혼밥·데이트", "14,000원", R("1차 (2027 8~9월)")],
    ["아시안", "베트남 캐주얼: 하노이 쌀국수, 분짜, 반쎄오", "로드샵 + 컨세션, 주거·오피스", "20~40대 직장인, 1인 가구", "11,000원", "2차 (2027 하반기 기획)"],
    ["보울", "마르쉐 키친(가제): 보울, 샐러드, 롤, 멕시칸 보울", "백화점 델리", "20~40대 직장인, 쇼핑객", "12,500원", "선개발 (백화점 요청 시)"],
  ], L, 1.78, CW, [1.0, 3.15, 1.6, 1.85, 0.88, 1.25], { fontSize: 9.5, headSize: 10, rowH: [0.36, 0.55, 0.55, 0.55, 0.55, 0.55], margin: [2, 4, 2, 4] });
  note(s, "별도 트랙: 온기정(솥밥, 자문밖 리뉴얼)   |   3차 검토: 이북삼계탕(2028)   |   피자&파스타는 퓨전양식에 통합", 5.0, 10);
  textBox(s, L, 5.4, CW, 0.95, [
    { t: "창희옥과 베트남은 점심 1인 수요가 겹쳐 베트남은 다른 오피스 권역에 출점하고, 퓨전양식은 주거·대학가, 퓨전일식은 대학가·번화가로 나눔", b: true, s: 10, after: 4 },
    { t: "마르쉐 키친은 백화점이 시티마르쉐, 밀리언즈, 카페아모제 리뉴얼·철수를 요구하면 백화점 직영 1호점으로 시작", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "1차 3개 로드샵, 2차 베트남, 마르쉐 키친 선개발");
}


}
{
// ---------- 3. 브랜드별 선정 이유와 과제 ----------
{
  const s = newSlide("4. 브랜드 선정",
    "사용자 작성 '브랜드 전개 2차 보완' 엑셀과 2026-12-17 결정 기준. 근거 출처: 김치찌개·오징어 매장 수는 공정위 정보공개서 요약 공시(2025 실적), 오징어 볶음 가격대와 원가는 오징어·쭈꾸미 시장 조사(2026-12-17), 피자몰 조각 매장과 디트로이트 전문점은 피자 시장 조사(2026-12-17), 4개국 27개 브랜드는 가성비 패밀리레스토랑 분석(2026-12), CoCo이찌방야 39개(2025-07)와 이쿠라 더현대 서울(2026-10)은 카레·오믈렛 조사와 한국 벤치마킹, 쌀국수 참고 매장 리뷰 48건은 3C 고객 분석. 퓨처랩 보유 쌀국수 레시피는 사용자 확인. 외부 쌀국수 브랜드 콜라보는 사용자 확인(2026-12-07).\n" +
    "콘셉트 문구(가안, 고객 발언 아님)\n창희옥: 점심엔 김치찌개 한 그릇, 저녁엔 김치구이 한 판\n퓨전양식: 혼자 와도 사각 피자 한 판, 둘이면 함박까지\n퓨전일식: 눈앞에서 부쳐 주는 오믈렛, 골라 먹는 카레\n베트남: 국물부터 마셔 봐, 여기 쌀국수는 달라");
  headline(s, "1차 3개는 시장 근거와 퓨처랩 개발 경험으로 로드샵에서 검증하고, 근거가 약한 디트로이트 피자와 오믈렛 차별화는 오픈 전 메뉴 설계로 보완해야 함");
  subhead(s, "브랜드별 선정 이유와 과제");
  const bw = 1.882, bg = 0.08, by = 2.12, bh = 4.25;
  const br = [
    ["창희옥 (1차 3~4월)", "돼지김치찌개, 김치구이·김치볶음", ["김치찌개 브랜드 매장형 유지: 백채 188개, 배부장 65개 (2025 공시)", "오징어 볶음 1인 13,000~14,000원 식사형 성립 (해탄 60개)", "퓨처랩 개발 경험, 개발 3개월"], ["김치찌개는 따라 하기 쉬워 매장 김치 숙성으로 차별화", "오징어 원가 변동: 원양·수입 냉동으로 규격 고정", "쭈꾸미는 3~5월 제철 한정으로 시험"]],
    ["퓨전양식 (1차 5~6월)", "1인 디트로이트 팬 피자, 함박, 목살", ["피자몰 조각 매장 3개 → 25개, 수요가 1인·조각으로 이동", "4개국 27개 브랜드 중 성장기 3개, 그중 2개가 한국 중저가 양식", "공항 T1 피자·파스타 매장 없음"], ["국내 디트로이트 전문점 확장 사례 없음, 1인 팬으로 진입", "한 판 12~15분 굽기, 반쯤 구운 팬 운영", "소고기 대신 함박·목살로 진입가 9,900원~"]],
    ["퓨전일식 (1차 8~9월)", "즉석 몬스터 오믈렛, 철판볶음 카레, 스프 카레", ["아모제 오므토토마토 운영 경험", "일본식 카레 체인 18년째 운영 (CoCo 39개, 아비꼬)", "철판볶음 카레 국내 전문점 없음"], ["오믈렛+카레 조합, 눈앞 철판 오믈렛(이쿠라) 이미 있음", "오믈렛 시연 숙련 의존, 카레 소스 반조리", "메뉴 20종을 대표 1종과 사이즈 단계로 축소"]],
    ["베트남 캐주얼 (2차)", "하노이 쌀국수, 분짜, 반쎄오", ["퓨처랩 보유 쌀국수 레시피", "쌀국수 참고 매장 리뷰 48건", "로드샵 뒤 컨세션 1인 쌀국수로 확장 경로 있음"], ["장시간 육수 조리", "창희옥과 점심 1인 국물 수요 겹침, 상권 분리", "어려우면 채용 또는 외부 쌀국수 브랜드 콜라보 협의"]],
    ["마르쉐 키친 (선개발)", "보울, 샐러드, 롤, 멕시칸 보울", ["아모제 마르쉐, 시티마르쉐 운영 경험", "퓨처랩 멕시칸 메뉴 개발 경험", "조립형이라 운영 난이도 낮음"], ["백화점 기존 델리 매출로 보울 수요 확인", "보울·샐러드 과밀, 치폴레 백화점 진입 (2026-10 보도)", "백화점 리뉴얼 요청 시 1호점, 그 전까지 선개발"]],
  ];
  br.forEach((b, i) => {
    const x = L + i * (bw + bg);
    headerBox(s, x, by, bw, 0.42, b[0], NAVY, 10.5);
    textBox(s, x, by + 0.42, bw, bh - 0.42, [{ t: b[1], c: BLUE, s: 9.5, after: 4 }, { t: "선정 이유", c: BLUE, s: 9.5 }]
      .concat(b[2].map(t => ({ t, b: true, s: 9, after: 2 })))
      .concat([{ t: "과제", c: RED, s: 9.5 }])
      .concat(b[3].map(t => ({ t, b: true, s: 9, after: 2 }))), { border: BLACK, margin: [4, 4, 4, 4] });
  });
  banner(s, "브랜드별 선정 근거와 오픈 전 보완 과제 확정");
}


}

pageEdge("4. 브랜드 선정");
pageType("4. 브랜드 선정");
// ---------- 본문 브랜드 3장 (사진, 도표 위주) ----------
function vConcept(b) {
  const s = newSlide(b.title, b.n1);
  headline(s, b.h1);
  photo(s, L, 1.8, 4.3, 4.55, b.hero[0], b.hero[1]);
  const rx = L + 4.5, rw = CW - 4.5;
  bigText(s, rx, 1.78, rw, 0.5, b.name, 24, NAVY, "left");
  bigText(s, rx, 2.26, rw, 0.3, b.cat, 10.5, MID, "left");
  bigText(s, rx, 2.56, rw, 0.36, b.slogan, 12.5, BLACK, "left");
  const kw = (rw - 0.2) / 3;
  b.kpi.forEach((k, i) => kpi(s, rx + i * (kw + 0.1), 3.0, kw, 0.85, k[0], k[1], i === 1 ? RED : NAVY));
  barChart(s, rx, 3.97, rw, 2.4, b.chart);
  banner(s, b.b1);
}
function vStore(b) {
  const s = newSlide(b.title, b.n2);
  headline(s, b.h2);
  const pw = (CW - 0.3) / 3;
  b.photos.forEach((p, i) => {
    const x = L + i * (pw + 0.15);
    photo(s, x, 1.8, pw, 3.45, p[0], p[1]);
    bigText(s, x, 5.28, pw, 0.3, p[3] || "", 11, BLACK);
    bigText(s, x, 5.56, pw, 0.28, p[2], 9.5, MID);
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.92, w: CW, h: 0.45, fill: { color: LIGHT }, line: { color: LIGHT } });
  bigText(s, L, 5.92, CW, 0.45, b.storeKey, 11.5, NAVY);
  banner(s, b.b2);
}
function vMenu(b) {
  const s = newSlide(b.title, b.n3);
  headline(s, b.h3);
  const pw = (CW - 0.45) / 4;
  b.menus.forEach((m, i) => {
    const x = L + i * (pw + 0.15);
    photo(s, x, 1.8, pw, 2.45, m[0], m[1]);
    bigText(s, x, 4.3, pw, 0.3, m[3] || m[0], 11.5, BLACK);
    bigText(s, x, 4.6, pw, 0.3, m[4] || "[ ]원", 12, i === 0 ? RED : NAVY);
  });
  const fw = CW / b.flow.length;
  b.flow.forEach((f, i) => {
    const x = L + i * fw;
    chevron(s, x, 5.08, fw + (i < b.flow.length - 1 ? 0.05 : 0), 0.42, f[0], 11, i === b.flow.length - 1 ? RED : NAVY);
    bigText(s, x, 5.55, fw - 0.15, 0.8, f[1], 10, BLACK);
  });
  banner(s, b.b3);
}
[B1, B2, B3].forEach(b => { vConcept(b); vStore(b); vMenu(b); vBoard(b); });
// ---------- 5. 런칭 일정 ----------
{
  const s = newSlide("6. 런칭 일정", "오픈 시기는 사용자 확정(2026-12-17): 한식 3~4월, 퓨전양식 5~6월, 퓨전일식 8~9월. 1월 기획 착수, 2월 확정 순서는 2026-12-07 확정. 중간 판정 3개월, 확정 판정 6개월은 v10 검증 기준. 2차 브랜드 일정은 제안. 한식2 1호점이 판정을 못 넘어도 다른 1차 브랜드는 일정대로 오픈(2026-12-17 사용자 결정).");
  headline(s, "메뉴 개발자 2명과 운영팀이 한 시기에 몰리지 않게 창희옥 3~4월, 퓨전양식 5~6월, 퓨전일식 8~9월로 간격을 두고 열어 하반기 유닛 표준화와 백화점 입점까지 이어가야 함");
  const x0 = L + 1.75, gw = CW - 1.75, mw = gw / 12, y0 = 1.85;
  headerBox(s, L, y0, 1.75, 0.36, "브랜드", NAVY, 11);
  for (let m = 0; m < 12; m++) headerBox(s, x0 + m * mw, y0, mw, 0.36, (m + 1) + "월", NAVY, 10.5);
  const rows = [
    ["창희옥", [[0, 2, "시제품, 점포 계약", NAVY], [2, 4, "오픈", RED], [4, 7, "중간 판정까지", "8EA9DB"], [7, 10, "확정 판정까지", "BDD7EE"], [10, 12, "표준화, 백화점 입점", "D9D9D9"]]],
    ["퓨전양식", [[0, 4, "기획, 개발, 점포 계약", NAVY], [4, 6, "오픈", RED], [6, 9, "중간 판정까지", "8EA9DB"], [9, 12, "확정 판정까지", "BDD7EE"]]],
    ["퓨전일식", [[0, 7, "기획, 개발, 점포 계약", NAVY], [7, 9, "오픈", RED], [9, 12, "중간 판정까지", "8EA9DB"]]],
    ["2차, 선개발", [[8, 12, "마르쉐 키친 선개발, 베트남 기획", "7F7F7F"]]],
  ];
  const rh = 0.62;
  rows.forEach((r, i) => {
    const y = y0 + 0.36 + i * rh;
    s.addShape(pres.shapes.RECTANGLE, { x: L, y, w: CW, h: rh, fill: { color: i % 2 ? "FAFAFA" : WHITE }, line: { color: "BFBFBF", width: 0.5 } });
    s.addText(r[0], { x: L, y, w: 1.75, h: rh, fontFace: F, fontSize: 11.5, bold: true, color: BLACK, align: "center", valign: "middle", margin: 0, isTextBox: true });
    r[1].forEach(([a, b2, t, c]) => {
      s.addShape(pres.shapes.RECTANGLE, { x: x0 + a * mw + 0.03, y: y + 0.12, w: (b2 - a) * mw - 0.06, h: rh - 0.24, fill: { color: c }, line: { color: c } });
      s.addText(t, { x: x0 + a * mw, y: y + 0.12, w: (b2 - a) * mw, h: rh - 0.24, fontFace: F, fontSize: 9, bold: true, color: (c === "BDD7EE" || c === "D9D9D9" || c === "8EA9DB") ? BLACK : WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true });
    });
  });
  const yb = y0 + 0.36 + rows.length * rh + 0.2;
  const w3 = (CW - 0.3) / 3;
  card(s, L, yb, w3, 1.55, "공통 원칙", [
    "1월 다수 브랜드 기획, 2월 확정",
    "브랜드 간 오픈 간격 2~3개월",
  ], NAVY, { size: 10 });
  card(s, L + w3 + 0.15, yb, w3, 1.55, "인력 배분", [
    "한식·일식 개발자: 창희옥 → 퓨전일식",
    "양식 개발자: 퓨전양식 전담",
  ], NAVY, { size: 10 });
  card(s, L + 2 * (w3 + 0.15), yb, w3, 1.55, "일정 원칙", [
    "창희옥 판정 결과와 관계없이 다른 브랜드 일정 유지",
    "판정 통과 브랜드만 하반기 확장",
  ], NAVY, { size: 10 });
  banner(s, "3~4월, 5~6월, 8~9월 순차 오픈");
}


// ---------- 본문 5. 마르쉐 키친 선개발 트랙 ----------
{
  const s = newSlide("7. 마르쉐 키친과 메가프랜차이즈", "사용자 지시(2026-12-17): 마르쉐 키친은 업무 우선순위상 후순위. 백화점이 기존 시티마르쉐, 밀리언즈, 카페아모제를 식상하다며 리뉴얼하거나 빼라고 할 때 바로 넣을 수 있게 선개발만 해 둠. 기획, 런칭, 직영 1호점 운영은 퓨처랩. 1호점은 백화점 매장에서 시작. 인큐베이팅으로 유닛을 표준화한 뒤 다른 컨세션 매장 리뉴얼, 신규 입점은 컨세션사업본부 역할이고 오픈 세팅은 퓨처랩이 맡음. 2026-12-07의 '로드샵 직영, 가맹은 퓨처랩' 목표를 대체함. 콘셉트는 보울, 멕시칸 보울 패스트캐주얼(2026-12-04 확정), 개발 기간 3개월은 엑셀 기준.");
  headline(s, "백화점이 기존 델리 매장의 리뉴얼을 요청할 때 바로 넣을 브랜드가 필요하므로, 마르쉐 키친은 선개발해 두고 요청이 오면 백화점 직영 1호점으로 시작해야 함");
  subhead(s, "전개 흐름과 역할", L, 1.74, CW);
  const sw = CW / 4, y = 2.1;
  const st = [
    ["1. 기획, 선개발", "퓨처랩", ["보울, 멕시칸 보울 콘셉트", "메뉴, 디자인 선개발", "1차 3개 브랜드 뒤 착수"]],
    ["2. 백화점 직영 1호점", "퓨처랩", ["백화점 리뉴얼 요청 시 오픈", "1호점 직접 운영", "개발 기간 3개월"]],
    ["3. 인큐베이팅, 유닛 표준화", "퓨처랩", ["표준 레시피, 매뉴얼", "표준 투자비, 공급 방식", "다른 점장 운영 재현 확인"]],
    ["4. 컨세션 리뉴얼, 신규 입점", "컨세션사업본부 (오픈 세팅 퓨처랩)", ["다른 백화점, 컨세션 매장", "기존 매장 리뉴얼 전환", "신규 사업장 입점"]],
  ];
  st.forEach((v, i) => {
    const x = L + i * sw;
    chevron(s, x, y, sw + (i < 3 ? 0.05 : 0), 0.6, v[0], 10.5, i === 1 ? RED : NAVY);
    textBox(s, x + 0.05, y + 0.7, sw - 0.1, 1.85, [{ t: v[1], c: i === 3 ? RED : BLUE, s: 10.5, after: 5 }].concat(v[2].map(t => ({ t, b: true, s: 10, after: 3 }))), { border: i === 1 ? RED : BLACK, valign: "middle" });
  });
  const by = 4.85, bw = (CW - 0.2) / 2;
  headerBox(s, L, by, bw, 0.38, "1호점을 여는 시점", RED, 11.5);
  textBox(s, L, by + 0.38, bw, 1.12, [
    { t: "백화점이 시티마르쉐, 밀리언즈, 카페아모제의", b: true, s: 10.5, after: 2 },
    { t: "리뉴얼을 요청할 때", b: true, s: 10.5, after: 2 },
    { t: "그 자리에 마르쉐 키친 직영 1호점 오픈", s: 10, c: RED },
  ], { border: RED, valign: "middle" });
  headerBox(s, L + bw + 0.2, by, bw, 0.38, "1차 브랜드와 다른 점", NAVY, 11.5);
  textBox(s, L + bw + 0.2, by + 0.38, bw, 1.12, [
    { t: "로드샵 검증 없이 백화점에서 시작", b: true, s: 10.5, after: 2 },
    { t: "우선순위는 후순위, 개발만 앞서 해 둠", b: true, s: 10.5, after: 2 },
    { t: "경영계획 목표 3: 기존 사이트 내 저투자 전환", b: true, s: 10.5, after: 2 },
    { t: "확장은 컨세션사업본부, 오픈 세팅은 퓨처랩", s: 10, c: MID },
  ], { border: NAVY, valign: "middle" });
  banner(s, "선개발 후 대기, 백화점 요청 시 직영 1호점");
}


pageMega1("7. 마르쉐 키친과 메가프랜차이즈");
pageMega2("7. 마르쉐 키친과 메가프랜차이즈");
// ---------- 본문 6. 검증 게이트 ----------
{
  const s = newSlide("8. 검증 기준과 손익", "영업장이익률 10%와 GOP 30%는 회장 임원 교육 자료(뉴스타트 프로젝트, 2026-12-17)의 아모제 표준 손익 모델(원가+인건비 60%, 제경비 10%, GOP 30%, 임대료 등 20%, 영업장이익 10%). 1차 검증 지표와 판정 시점은 사업전개 전략안 v10 8쪽. 목표값은 1월 승인. 한식 1호점이 판정을 못 넘어도 다른 1차 브랜드는 일정대로 오픈(2026-12-17 사용자 결정). 지표 표와 리스크는 부록 12.");
  headline(s, "측정 없이 관리 없고 기준 없이 관리 없으므로, 파일럿샵은 경영계획 지표와 표준 손익 모델로 판정하고 통과 브랜드만 유닛 표준화와 백화점 입점으로 넘겨야 함");
  const steps = [["오픈", "파일럿샵 직영 1호점"], ["3개월 중간 판정", "통과 시 유입 확대, 확장 후보지 검토"], ["6개월 확정 판정", "통과 시 유닛 표준화, 백화점 입점"], ["모델샵 전환 뒤", "컨세션 → 로드샵 → 가맹 확대"]];
  const sw = CW / 4;
  steps.forEach((t, i) => {
    chevron(s, L + i * sw, 1.95, sw + (i < 3 ? 0.05 : 0), 0.6, t[0], 12.5, i === 2 ? RED : NAVY);
    bigText(s, L + i * sw, 2.6, sw - 0.15, 0.35, t[1], 10, BLACK);
  });
  subhead(s, "판정 지표 4개", L, 3.2, CW);
  const kw = (CW - 0.45) / 4;
  [["핵심 메뉴 판매 비중", "목표 1월 확정"], ["원가+인건비", "60% 이하 (표준 손익)"], ["재방문율 30일, 90일", "목표 1월 확정"], ["영업장이익률", "10% 이상 (표준 손익)"]].forEach((k, i) => {
    const x = L + i * (kw + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 3.55, w: kw, h: 1.5, fill: { color: GRAY }, line: { color: "BFBFBF" } });
    bigText(s, x, 3.62, kw, 0.5, String(i + 1), 22, NAVY);
    bigText(s, x + 0.08, 4.12, kw - 0.16, 0.45, k[0], 11.5, BLACK);
    bigText(s, x, 4.57, kw, 0.4, k[1], 12, RED);
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.3, w: CW, h: 1.02, fill: { color: WHITE }, line: { color: RED, width: 1.25 } });
  textBox(s, L, 5.3, CW, 1.02, [
    { t: "판정: 경영기획실 집계, 월간 결산회의 보고   |   판정선은 제안, 1월 확정", s: 10, c: NAVY, after: 2 },
    { t: "손익분기(월매출 1.02억, 계산) 이상이고 영업장이익률 10% 미달: 확장 보류, 메뉴와 가격 조정 뒤 재판정", s: 10, after: 2 },
    { t: "4~6개월 평균 월매출이 손익분기 미달: 콘셉트 전환 또는 중단", s: 10, c: RED, after: 2 },
    { t: "최대 손실: 브랜드당 회수 불가 투자 3.5억 + 6개월 운영 적자 0.2억~1.2억 (매출 20~40% 미달, 계산), 상한은 1월 승인", s: 10, c: RED },
  ], { valign: "middle" });
  banner(s, "손익분기 1.02억, 브랜드당 회수 불가 투자 3.5억 안에서 검증");
}
{
// ---------- 4. 형태별 유닛 차이와 컨세션 손익 기준 ----------
{
  const s = newSlide("8. 검증 기준과 손익", "값이 들어가는 유닛 기준표와 투자비·손익 양식은 부록 2, 3. 컨세션형 화기, 배기 조건은 인천공항 입주자 시설공사 가이드북 [원문확인] 기준으로 사업장별 확인. 전기 조리 우선 검토는 판단. 공항 T2 자사 매장 손익은 사용자 확인(2026-12-03). 손실 분해 자료는 컨세션사업본부에 요청(12월 9일 미팅).");
  headline(s, "로드샵과 컨세션은 임차 방식, 주방 조건, 메뉴 구성이 달라 형태별 유닛을 따로 표준화하고, 컨세션은 매출이 아닌 손익분기 매출로 출점 여부를 판단해야 함");
  subhead(s, "형태별 유닛 차이");
  table(s, [
    ["항목", "로드샵형", "컨세션형 (공항 등)", "백화점·몰형"],
    ["용도", "파일럿샵, 로드샵 확장 매장", "컨세션사업본부 출점", "마르쉐 키친 1호점, 백화점·몰 입점"],
    ["임차 방식", "임차료", "영업요율 또는 최소보장임대료", "백화점 수수료"],
    ["주방", "매장 조리", "화기, 배기 조건별 (전기 조리 우선 검토)", "사업장 조건별"],
    ["메뉴 구성", "대표 메뉴 중심", "1인분 메뉴 중심", "사업장 조건별"],
    ["공급 방식", "매장 조리 + 1팩 제품 개발 → OEM(검토)", "OEM 반제품(검토)", "OEM 반제품(검토)"],
  ], L, 2.12, CW, [2.0, 2.4, 2.95, 2.38], { fontSize: 10, headSize: 10.5, rowH: 0.36 });
  headerBox(s, L, 4.5, 1.8, 1.8, "컨세션\n손익 기준", RED, 13);
  textBox(s, L + 1.8, 4.5, CW - 1.8, 1.8, [
    { t: "공항 T2 자사 매장 2곳은 매출 대비 수익이 발생하지 않음", c: RED, s: 11, after: 5 },
    { t: "손실을 임대 조건, 인건비, 원가, 매출로 나눈 자료로 컨세션형 손익분기 매출 기준 설정", b: true, s: 10.5, after: 4 },
    { t: "임대 조건과 주방 조건이 손익분기에 맞지 않으면 출점 보류", b: true, s: 10.5, after: 4 },
    { t: "점포별 투자 상한과 누적 손실 상한은 첫 점포 계약 전 승인", b: true, s: 10.5 },
  ], { border: RED, valign: "middle" });
  banner(s, "형태별 유닛 기준과 컨세션 손익분기 검토 체계 수립");
}


}

pageInvest("8. 검증 기준과 손익");
pageSalesBasis("8. 검증 기준과 손익");
pageFund("8. 검증 기준과 손익");
pagePL("8. 검증 기준과 손익");
{
// ---------- 12. 운영 원칙 ----------
{
  const s = newSlide("9. 운영, 공급, 마케팅", "참고 매장 사실은 사용자 확인 사항. 내부 노하우의 출처가 드러나지 않도록 매장명은 카테고리로만 적었다.");
  headline(s, "참고 매장은 본점이 상권에 자리잡았으나 매각 뒤 운영과 마케팅이 이어지지 못했으므로, 파일럿샵 직영 유지와 지원 조직 우선 구축을 운영 원칙으로 정해야 함");
  subhead(s, "참고 매장 사례");
  table(s, [
    ["참고 매장", "있었던 일", "도출한 원칙"],
    ["한식 참고 매장 본점\n양식 참고 매장 본점", "권리금이 높아 직영 본점을 매각한 뒤, 인수 운영자의 운영과 마케팅이 이어지지 못함", R("파일럿샵은 매각하지 않고, 핵심 인력 없이 운영되는지는 두 번째 매장에서 먼저 검증")],
  ], L, 2.12, CW, [1.9, 4.2, 3.63], { fontSize: 10.5, rowH: [0.38, 0.9] });
  subhead(s, "운영 원칙", L, 3.75);
  const pr = [
    ["파일럿샵 직영 유지", "권리금 차익이 생겨도 매각하지 않음"],
    ["지원 조직 우선 구축", "SV(슈퍼바이저), 오픈 지원, 교육 체계를 갖춘 뒤 점주 운영 매장 검토"],
    ["자체 브랜드 컨세션 1호점 공동 운영", "모델샵 전환(2차 검증) 뒤 출점, 품질 기준은 퓨처랩이 관리"],
    ["1호점 직접 조리, 1팩 제품 개발", "1호점은 매장에서 직접 조리하면서 1팩 제품을 함께 개발"],
    ["오픈 간격 설정", "브랜드 간 오픈 간격 2~3개월"],
    ["상품 완성 → 운영 검증 → 마케팅 확대", "3개월 중간 판정을 통과하기 전에는 광고, 체험단으로 손님을 늘리지 않음"],
  ];
  const pw = 3.11, pg = 0.2, ph = 1.0;
  pr.forEach((p, i) => {
    const x = L + (i % 3) * (pw + pg), yy = 4.1 + Math.floor(i / 3) * (ph + 0.1);
    headerBox(s, x, yy, pw, 0.36, p[0], NAVY, 10.5);
    textBox(s, x, yy + 0.36, pw, ph - 0.36, [{ t: p[1], s: 10 }], { border: BLACK, align: "center", valign: "middle" });
  });
  banner(s, "파일럿샵 매각 금지와 오픈 간격 등 6대 운영 원칙 수립");
}


}
{
// ---------- 13. 공급 체계 ----------
{
  const s = newSlide("9. 운영, 공급, 마케팅", "CK 없음, 구매 담당 있음 [사용자확인 2026-12-02]. 품목별 판단은 추론. 2027년 하반기 첫 컨세션 매장은 공급 방식 결정 전이라 매장 조리가 가능한 사업장에서 파일럿샵에서 검증한 김치찌개 1인분 메뉴로 한정(판단). OEM 조건(최소 발주량, 단가, 분할 배합, 비밀유지)은 2월까지 구매 담당이 확인. OEM은 제조사 품질 점검과 배합 분리 관리까지 필요. 공항 직원 급식 주방의 사전 조리 활용은 영업신고 범위(외부 매장 반출)와 함께 확인 필요. OEM은 결정이 아니라 우선 검토 권고.");
  headline(s, "CK가 없는 대신 구매팀이 OEM 업체 조건을 먼저 확인하고, 1호점은 매장 조리와 함께 1팩 제품을 개발해 2028년에 공급 방식을 결정해야 함");
  table(s, [
    ["품목", "2027 파일럿샵, 백화점 입점", "2028 표준화 (검토안)", "컨세션 매장 (공급 방식 결정 뒤)", "확인할 점"],
    ["김치 (찌개, 구이용)", "매장 숙성", "김치 베이스 OEM + 매장 최종 배합", "OEM 베이스 + 매장 숙성 매뉴얼", "OEM 업체가 베이스와 최종 배합의 분리 생산을 받는지"],
    ["김치구이, 불고기 양념육", "매장 양념, 직화", "양념육 OEM 또는 매장 조리 유지", "팬 조리 1인분 세트", "직화와 팬 조리의 맛 차이(블라인드 시식)"],
    ["피자 도우", "매장 반죽, 발효", "냉동 도우 OEM 또는 매장 반죽 유지", "냉동 도우 + 전기 오븐", "OEM 품질 차이가 작은 품목으로 판단"],
    ["오믈렛 소스, 카레", "매장 조리", "소스, 카레 베이스 OEM", "OEM 베이스 + 매장 마무리", "조리 시연 숙련도 교육"],
    ["쌀국수 육수 (2차 베트남)", "매장 장시간 조리 (보유 레시피)", "육수 OEM(농축, 냉동)", "OEM 필요(판단)", R("대표 메뉴 맛을 외부에 맡기는 품목(판단)")],
  ], L, 1.78, CW, [1.75, 1.3, 2.25, 1.98, 2.45], { fontSize: 9.5, rowH: [0.34, 0.46, 0.46, 0.46, 0.46, 0.46], headSize: 10 });
  textBox(s, L, 4.5, CW, 0.5, [{ t: "첫 컨세션(2028, 모델샵 전환 뒤): 매장 조리가 가능한 사업장에서 김치찌개 1인분 메뉴부터. 1호점에서 개발한 1팩 제품으로 매장 조리 부담을 줄임", c: RED, s: 9.5 }], { border: RED, valign: "middle" });
  const by = 5.08, bw = 4.78;
  card(s, L, by, bw, 1.32, "OEM 생산 (우선 검토)", [
    "초기 투자가 적음, 업체 관리는 경영기획실 구매팀",
    "최소 발주량이 수요보다 크면 여러 품목을 한 업체에 묶어 협상",
    "핵심 레시피와 최종 배합은 내부 관리, 비밀유지계약 체결",
  ], BLUE, { size: 9.5, after: 1, hh: 0.32 });
  card(s, L + bw + 0.17, by, bw, 1.32, "CK 구축 (매장 수가 늘면 재검토)", [
    "예상 생산량, 물류비, 제조원가, 설비 투자비, 가동률을 OEM과 비교해 결정",
    "레시피 보호와 품질 관리에 유리",
    "생산, 품질 조직을 새로 갖춰야 함",
  ], NAVY, { size: 9.5, after: 1, hh: 0.32 });
  banner(s, "품목별 OEM 조건은 2월까지 구매팀이 후보 비교표로 확인");
}


}

pageMarketing("9. 운영, 공급, 마케팅");
{
// ---------- 14. 성장 로드맵 ----------
{
  const s = newSlide("10. 성장 로드맵과 추진 방향", "모든 브랜드 2027년 1~2분기 오픈(한식 3월), 하반기 컨세션과 직영 추가 출점은 사용자 확정 목표(2026-12-07). 한식 외 오픈 월은 제안. 점포 계약, 채용, 예산 승인 뒤 확정. 한식 3월 오픈 기준 직영 1년 운영은 빨라도 2028년 3월(계산). 컨세션사업본부의 [2027]년 4~5월 컨세션 신규 매장은 부록 1.");
  headline(s, "2027년은 이익 구조 빌드업의 해라 창희옥 1차 검증 결과로 유닛 표준화와 백화점 입점을 정하고, 2028년 모델샵 전환 뒤 컨세션, 이후 로드샵과 가맹으로 확장해야 함");
  table(s, [
    ["구분", "2027 (빌드업)", "2028 (확장)", "2029~"],
    ["브랜드 개발", R("1차 3개: 창희옥(3~4월), 퓨전양식(5~6월), 퓨전일식(8~9월). 베트남 기획, 마르쉐 키친 선개발"), "2차 베트남, 후순위 후보 재검토", "-"],
    ["파일럿샵", "3곳 (브랜드당 1곳, 3~9월)", "2차 검증 통과 브랜드 모델샵 전환", "직영 유지"],
    ["백화점 입점", R("4분기 창희옥 (1차 검증 통과 시)"), "1차 검증 통과 브랜드 추가", "브랜드별 추가"],
    ["컨세션 자체 브랜드", "-", R("모델샵 전환 뒤 출점"), "추가 출점"],
    ["점주 운영 매장 (참고)", "-", "직영 1년 운영 이후 정보공개서 등록 가능 (한식 기준 2028년 3월 이후)", "3차 검증 뒤 점주 모집 검토"],
    ["검증", "창희옥 중간(6~7월), 확정(9~10월). 퓨전양식, 퓨전일식은 오픈 3개월, 6개월 뒤", "2차 (두 번째 매장)", "3차 (확장 사업성)"],
  ], L, 1.78, CW, [1.85, 2.6, 2.75, 2.53], { fontSize: 10, headSize: 11, rowH: [0.36, 0.5, 0.5, 0.5, 0.5, 0.5, 0.56] });
  textBox(s, L, 5.35, CW, 0.95, [
    { t: "참고", c: BLUE, s: 10.5, after: 2 },
    { t: "창희옥 오픈이 늦어지면 판정 월과 하반기 확장도 같은 만큼 미룸", b: true, s: 10 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "2027 빌드업, 2028 컨세션, 이후 로드샵·가맹");
}


}
{
// ---------- 15. 향후 추진 방향: 본부 시스템 구축 5단계 ----------
{
  const s = newSlide("10. 성장 로드맵과 추진 방향", "사용자 작성 'F&B 프랜차이즈 사업전개 전략안' 17쪽 '본부 시스템 구축 FLOW'를 퓨처랩 단계에 맞게 옮겼다. 빨간 글씨는 각 단계의 핵심 산출물. 브랜드별로 1번 한식부터 차례로 돌린다. 일정은 한식 2027년 3월 오픈 기준. 모델샵 전환은 2차 검증 뒤라 STEP 4를 2028년으로 둠. SI: 매장 공간 디자인 기준, BI: 브랜드 로고·디자인 기준, VMD: 매장 진열 연출.");
  headline(s, "창희옥부터 1차 검증 결과를 바탕으로 파일럿샵 진단, 전략 수립, 조직 설계, 시스템 정비, 매뉴얼 정비 순으로 다점포 운영 체계를 갖춰야 함");
  subhead(s, "퓨처랩 브랜드 본부 시스템 구축 FLOW (창희옥 기준 일정)");
  const w = 1.89, g = 0.07, y = 2.15;
  const steps = [
    ["STEP 1", "파일럿샵 진단", "2027 6~9월", ["파일럿샵 강점, 보완점 진단", R("1차 중간 판정(6월), 확정 판정(9월) 분석"), "대표 메뉴 판매, 재방문 분석", "운영 이슈와 개선 과제 도출", "손익 구조 진단"]],
    ["STEP 2", "전략 수립", "2027 3분기", [R("유닛 표준화 착수, 백화점 입점"), "상권 유형별 출점 전략", "확장 매장용 표준 레시피", "컨세션용 1인분 메뉴", "매장별 손익 계획"]],
    ["STEP 3", "조직 설계", "2027 3분기", [R("표준화·백화점 입점 단계 조직 설계"), "필요 인력 포지션 분석", "직무별 업무 분장", "경력직 채용", "성과 평가 지표 설정"]],
    ["STEP 4", "시스템 정비", "2028 (2차 검증 뒤)", [R("모델샵 전환 → 컨세션 확장"), "3C → STP 재정립, 콘셉트·가격 재설계", "출점 상권 기준 정의", "표준 투자비, BEP 확정", "공급 방식(OEM 또는 CK) 확정"]],
    ["STEP 5", "매뉴얼 정비", "2028 하반기", [R("교육 커리큘럼 확립"), R("표준 매뉴얼 완성"), "- 추가 매장 운영 반영 개정", "- 인테리어, 간판, VMD", "- 디자인(SI, BI)", "- 정보공개서 등록 준비"]],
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


}

pageOrgChart("11. 조직");
pageDuties("11. 조직");
{
// ---------- 8. 리스크 및 대응 ----------
{
  const s = newSlide("12. 리스크 및 대응", "원칙과 겹치는 행(컨세션 매장 조리, 아시안 육수)은 공급 체계 장과 브랜드별 과제로 옮기고, 한식 점포 지연, 다수 브랜드 미달, 소유권·정산 이견을 추가함(총괄 판단). 한식 시제품은 사업부장이 퓨처랩 보유 레시피로 1월에 확정하고 메뉴 개발자 합류 뒤 정량화(판단). [5]월에 오므토와 마르쉐 키친이 함께 열려 운영팀장·주방관리 기준 간격이 필요(자사·문안 판단). 강남점 오므라이스 조리 인력의 잔류·전환 의사는 확인 필요. 양식 근거: 참고 매장 리뷰 6건(2026-12 검색).");
  headline(s, "3~9월 3개 브랜드 순차 오픈은 메뉴 개발자 2명, 운영팀장·주방관리 각 1명에 부담이 몰리고 창희옥 점포 일정이 촉박해, 이월과 철수 기준을 첫 점포 계약 전에 정해야 함");
  table(s, [
    ["리스크", "확인 시점", "대응 방안"],
    ["창희옥 점포 2월 계약 지연", "2027 1월 말", "배기·가스·전기를 갖춘 기존 음식점 자리 우선. 늦어지면 판정 월과 하반기 확장을 같은 개월 수만큼 이월"],
    ["메뉴 개발자 2명이 3개 브랜드와 마르쉐 키친 메뉴를 함께 개발", "오픈 8주 전", "창희옥은 사업부장 주관으로 1월 시제품 확정, 합류 뒤 정량화. 나머지는 오픈 8주 전 미확정 시 다음 순번 또는 하반기 이월"],
    ["운영팀장, 주방관리 각 1명이 3곳 순차 오픈", "2027 1월", "브랜드 간 오픈 간격 2~3개월, 점장·주방 책임자 오픈 2개월 전 채용"],
    ["퓨전양식, 퓨전일식 고객 근거 부족", "2027 2월", "1월 현장 조사와 1인 팬 피자, 철판볶음 카레 시식 조사로 보강"],
    ["1차 검증 기간이 짧아 오픈 초기 반응을 잘못 판단", "2027 6월", "재방문 측정 수단을 오픈 전 설치, 중간 판정은 대표 메뉴 지표 중심"],
    ["1차 중간 판정에서 여러 브랜드 동시 미달", "2027 6~9월", "하반기 확장은 통과 브랜드만, 인력 재배치, 신규 개발 보류"],
    ["퓨전일식 오믈렛 시연 숙련 인력 부족", "2027 6월", "오믈렛 마감 공정만 시연, 카레 소스 반조리, 어려우면 기본형으로 시작"],
    ["공통 원재료 통합구매 미확정", "2027 2월", "경영기획실 구매팀과 돼지고기, 계란 등 공통 원재료 통합구매 협의"],
    ["OEM 조건 불충족 (최소 발주량, 레시피 보호)", "2028 상반기", "추가 매장은 매장 조리로 열고, CK 검토를 앞당김"],
    ["파일럿샵 초기 손실, 퓨처랩 비용이 전사 영업이익 50억에 부담", "첫 점포 계약 전", "점포별 투자·누적 손실 상한, 월 손익 점검, 철수 기준 사전 승인"],
  ], L, 1.78, CW, [3.3, 1.3, 5.13], { fontSize: 9, headSize: 10, rowH: [0.3, 0.44, 0.44, 0.44, 0.4, 0.4, 0.4, 0.44, 0.4, 0.4, 0.4] });
  banner(s, "리스크별 확인 시점과 대응, 철수 기준 사전 확정");
}


}
// ---------- 8. 결정 요청 ----------
{
  const s = newSlide("13. 결정 요청 사항", "이번 보고는 2026-12-23 회장 브리핑. 상권과 대표 메뉴는 사용자 위임(2026-12-17)에 따라 판단해 본문에 넣었음(창희옥 안국·북촌·성수 핫플레이스 + 오피스 복합상권, 퓨전일식 대학가·번화가, 퓨전양식 대표 디트로이트 피자). 브랜드명 창희옥은 사용자 확정(2026-12-17).");
  headline(s, "투자 15억원은 자금 계획에, 매장 손익과 본사 인력 5명 인건비는 영업이익 50억원 계획에 반영해야 하므로, 이번 보고에서 착수와 채용을, 1월에 투자와 손실 상한을 승인받아야 함");
  table(s, [
    ["번호", "안건", "내용", "결정 시점"],
    ["1", "3개 브랜드 개발 착수", "한식 창희옥, 퓨전양식, 퓨전일식", { t: "이번 보고", c: RED }],
    ["2", "본사 인력 5명 채용", "메뉴 개발자 2명(1월), 운영팀장·주방관리(1~2월), 바이럴 1명(2월), 인건비는 1월 보고", { t: "이번 보고", c: RED }],
    ["3", "2027 투자와 손실 상한", "파일럿샵 5억 × 3곳 = 15억 (5억씩 심의 뒤 집행), 운영 적자 상한, 영업이익 50억 계획 반영", "1월"],
    ["4", "1호점 점포", "브랜드별 점포 계약 전 경영기획실 투자 심의 (창희옥 안국·북촌·성수 2월)", "2월부터"],
    ["5", "브랜드명", "퓨전양식, 퓨전일식 이름과 상표 출원", "2월"],
    ["6", "판정 기준", "손익분기 월매출 1.02억 (계산) 확정, 대표 메뉴 비중과 재방문율 목표값", "1월"],
  ], L, 1.85, CW, [0.75, 2.3, 4.95, 1.73], { fontSize: 12, rowH: 0.6 });
  banner(s, "이번 보고: 3개 브랜드 착수, 본사 인력 5명 채용 (투자 15억은 1월)");
}

{
// ---------- 20. 90일 실행 과제 (2027년 1~3월) ----------
{
  const s = newSlide("14. 90일 실행 과제", "90일은 2027년 1~3월 플랜(사용자 확인 2026-12-07 2차): 1월 다수 브랜드 1차 기획, 2월 확정 및 실행, 3월부터 순차 오픈. 이 계획은 2026년 12월 21~23일 중 보고. 메뉴 개발자 채용은 보고 직후 착수하고, 합류 전 시제품은 사업부장이 주관. 한식 3월 오픈을 위해 점포 계약은 2월 초까지 필요(판단), 그 전에 조리 방식, 점포 조건, 투자 상한 승인이 끝나야 함. 배기·가스·전기가 갖춰진 기존 음식점 자리를 우선 보는 것은 일정 완충(판단). 공항 T2 손익 구조 자료는 12월 9일 미팅에서 요청하고 입찰 일정도 함께 확인. 강남점 주방 활용은 폐점 일정에 따라 확인 필요.");
  headline(s, "1월에 3개 브랜드 1차 기획과 창희옥 점포 조건, 투자 상한을 확정하고, 2월에 점포 계약과 착공을 마쳐 창희옥 파일럿샵을 3~4월에 열어야 함");
  const cw3 = 3.11, gap = 0.2, y = 1.78, h = 4.55;
  const cols = [
    ["1월  다수 브랜드 1차 기획", NAVY, [
      "3개 브랜드 콘셉트와 대표 메뉴 1차안, 창희옥 시제품 확정 (사업부장 주관, 메뉴 개발자 합류 후 인계)",
      "테스트 주방 확보 (강남점 주방 활용 검토)",
      "창희옥 조리 방식, 점포 조건 확정, 기존 음식점 자리 우선 탐색 (사업부장, 경영기획실)",
      "투자 총액·점포별 상한, 검증 지표 정의서 승인 (경영기획실)",
      "퓨전양식, 퓨전일식 고객 근거 현장 조사",
      "운영팀장, 주방관리, 바이럴 마케팅 채용, 디자인 외주 선정",
      "공통 원재료 통합구매 협의 (경영기획실 구매팀)",
      "공항 T2 손익 자료, 입찰 일정 정리 (컨세션사업본부)",
    ]],
    ["2월  확정 및 실행", BLUE, [
      "브랜드별 오픈 월 확정",
      "창희옥 점포 계약, 착공, 인허가",
      "창희옥 점장, 주방 책임자 채용",
      "재방문 측정 수단(POS, 카드 데이터) 설치, 창희옥 오픈 전 완료",
      "퓨전양식, 퓨전일식 상권 확정과 브랜드명 결정",
      "컨세션 외부 브랜드 유치 여부 협의 (컨세션사업본부)",
      "품목별 OEM 후보 비교표 (구매팀)",
    ]],
    ["3월~  순차 오픈", RED, [
      "창희옥 파일럿샵 오픈(3~4월), 1개월 차 초기 지표 점검",
      "퓨전양식 점포 계약, 공사, 오픈 교육 (5~6월 오픈)",
      "퓨전일식 시제품 개발 착수 (8~9월 오픈)",
      "컨세션 사업장 주방 조건표와 식음 매장 목록 (컨세션사업본부)",
    ]],
  ];
  cols.forEach((c, i) => {
    card(s, L + i * (cw3 + gap), y, cw3, h, c[0], c[2], c[1], { size: 10, after: 5, border: c[1], valign: "top" });
  });
  banner(s, "12월 보고 승인 후 채용 착수, 1분기 결과는 4월 초 보고");
}


}
// ---------- 1. 사업 배경 ----------
{
  const s = newSlide("부록 1. 3C 진단", "3C 분석(2026-12-02)과 사업전개 전략안 v10 3쪽의 요점. 리뷰 인용은 김치찌개 전문 경쟁 매장 리뷰 126건 중 1건(리뷰 플랫폼 원문). 아워홈, 본아이에프, 치폴레는 보도 기준. 공항 T2 손익은 사용자 확인(2026-12-03).");
  headline(s, "아모제는 공항 등 컨세션 사업장 운영 기반이 있으나 대표 메뉴로 손님을 모으는 자체 브랜드가 없어, 로드샵에서 검증한 브랜드를 자사 사업장과 입찰에 내세워야 함");
  const w3 = (CW - 0.3) / 3, y = 1.8, h = 2.95;
  card(s, L, y, w3, h, "자사 (Company)", [
    { t: "강점", s: 10.5, after: 2 },
    { t: "공항 등 컨세션 사업장 운영 경험", b: true, s: 10, after: 2 },
    { t: "검증된 브랜드를 자사 사업장에 낼 기회", b: true, s: 10, after: 2 },
    { t: "퓨처랩 한식, 양식, 쌀국수, 멕시칸 개발 경험", b: true, s: 10, after: 6 },
    { t: "보완점", s: 10.5, c: RED, after: 2 },
    { t: "대표 메뉴로 찾아오는 자체 브랜드 부재", b: true, s: 10, c: RED, after: 2 },
    { t: "CK(센트럴키친) 없음", b: true, s: 10, c: RED },
  ]);
  card(s, L + w3 + 0.15, y, w3, h, "경쟁 (Competitor)", [
    { t: "유리한 점", s: 10.5, after: 2 },
    { t: "1인 김치찌개 식사형은 유지, 저녁 구이 중심 브랜드는 2025년 매장 감소", b: true, s: 10, after: 2 },
    { t: "공항 T1에 피자·파스타 매장 없음", b: true, s: 10, after: 6 },
    { t: "주의할 점", s: 10.5, c: RED, after: 2 },
    { t: "급식 대기업이 자체 브랜드로 컨세션 진입 모색(보도)", b: true, s: 10, c: RED, after: 2 },
    { t: "돈카츠, 보울 과밀", b: true, s: 10, c: RED },
  ]);
  card(s, L + 2 * (w3 + 0.15), y, w3, h, "고객 (Customer)", [
    { t: "유리한 점", s: 10.5, after: 2 },
    { t: "\"점심에 오직 김치찌개만을 먹으러 가도 인정\"(경쟁 매장 리뷰)", b: true, s: 10, after: 2 },
    { t: "오피스 김치찌개 맛집은 1인 1~1.3만원 형성", b: true, s: 10, after: 6 },
    { t: "주의할 점", s: 10.5, c: RED, after: 2 },
    { t: "양식, 일식은 로드샵 고객 근거 보강 필요", b: true, s: 10, c: RED, after: 2 },
    { t: "방송 노출 웨이팅은 재방문으로 이어지는지 미지수", b: true, s: 10, c: RED },
  ]);
  subhead(s, "퓨처랩 과제", L, 4.9, CW);
  textBox(s, L, 5.24, CW, 1.12, [
    { t: "브랜드마다 손님이 찾아올 이유가 되는 대표 메뉴를 먼저 완성", b: true, s: 11, after: 3 },
    { t: "백화점, 컨세션 매장에서도 파일럿샵과 같은 품질이 나오도록 레시피와 공급 방식 표준화", b: true, s: 11, after: 3 },
    { t: "방송, SNS 노출보다 재방문율과 핵심 메뉴 판매 비중으로 성과 측정", b: true, s: 11 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "줄 서는 자체 브랜드로 입찰 경쟁력 확보");
}

// ---------- 2. 후보 브랜드 8개 ----------
{
  const s = newSlide("부록 2. 후보 브랜드", "사용자 작성 '브랜드 전개 2차' 엑셀(2026-12-17) 요약. 피자&파스타(G열)는 출점유형과 상권이 마르쉐키친(H열)과 같아 복사 오류 가능성이 있고, 메뉴가 퓨전양식과 겹쳐 통합함(사용자 결정). 판정은 2026-12-17 사용자 결정과 제안을 합친 것.");
  headline(s, "퓨처랩 후보 8개는 한식 3개, 양식 3개, 기타 외식 2개이며, 피자&파스타는 퓨전양식과 메뉴가 겹치므로 통합해 7개 브랜드로 우선순위를 정해야 함");
  const R1 = (t) => ({ t, c: RED });
  table(s, [
    ["구분", "브랜드", "메뉴 콘셉트", "출점 형태", "객단가", "개발", "판정"],
    ["한식", "창희옥", "김치찌개 + 돌판 구이", "로드샵", "13,000원", "3개월", R1("1차")],
    ["한식", "온기정", "솥밥 + 철판구이 + 뚝배기", "컨세션, 백화점", "18,000원", "6개월", "별도 트랙"],
    ["한식", "이북삼계탕", "삼계탕, 닭곰탕", "컨세션, 백화점", "15,000원", "6개월", "3차 검토"],
    ["양식", "퓨전양식", "디트로이트 피자, 파스타, 스테이크", "로드샵, 백화점", "11,000원", "6개월", R1("1차")],
    ["양식", "피자&파스타", "피자, 파스타 패스트캐주얼", "백화점, 특수상권", "11,000원", "3개월", R1("퓨전양식에 통합")],
    ["양식", "퓨전일식", "일본 카레 + 오믈렛", "로드샵, 컨세션, 백화점", "14,000원", "6개월", R1("1차")],
    ["기타", "마르쉐 키친", "보울, 샐러드, 롤", "백화점 직영 1호점", "12,500원", "3개월", "선개발"],
    ["기타", "베트남 캐주얼", "쌀국수, 분짜, 반쎄오", "로드샵, 컨세션", "11,000원", "6개월", "2차"],
  ], L, 1.8, CW, [0.75, 1.35, 2.5, 1.85, 1.05, 0.8, 1.43], { fontSize: 10.5, rowH: 0.47 });
  note(s, "엑셀 분류 기준: 퓨전일식은 양식 묶음에 포함. 온기정은 자문밖 리뉴얼(솥밥, 철판) 방향과 같아 컨세션사업본부 트랙으로 구분", 6.1, 9);
  banner(s, "8개 후보를 7개 브랜드로 정리");
}

// ---------- 2. 우선순위 평가 ----------
{
  const s = newSlide("부록 3. 우선순위 평가", "평가는 엑셀 보완 시트 25~31행. 노하우와 운영 난이도는 판단, 고객 근거는 3C 고객 분석과 v10 기준(김치찌개 경쟁 매장 리뷰 126건, 디트로이트 피자 참고 매장 리뷰 6건, 쌀국수 참고 매장 리뷰 48건). 1차 3개는 사용자 결정(2026-12-17)이고, 퓨전양식의 고객 근거 '중'은 1월 현장 조사로 보강.");
  headline(s, "로드샵 검증 가능성, 퓨처랩 개발 경험, 고객 근거를 기준으로 창희옥, 퓨전양식, 퓨전일식을 1차, 베트남을 2차로 두고 마르쉐 키친은 선개발해야 함");
  const H = (t) => ({ t, c: RED });
  table(s, [
    ["브랜드", "브랜드 유형", "퓨처랩 노하우", "고객 근거", "운영 난이도", "우선순위"],
    ["창희옥", "로드샵 검증형", "상 (개발 3개월)", "상 (경쟁 매장 리뷰 반응)", "중 (매장 김치 숙성)", H("1차, 3~4월")],
    ["퓨전양식", "로드샵 검증형 (중대형)", "중 (4개국 사례 분석)", "중 (보강 필요)", "중상 (오븐, 그릴)", H("1차, 5~6월")],
    ["퓨전일식", "로드샵 검증형", "중상 (오므토토마토 운영)", "중 (디어브로스 현장)", "중상 (즉석 조리 숙련)", H("1차, 8~9월")],
    ["마르쉐 키친", "백화점 대응형", "중상 (델리 운영)", "중 (매장 데이터 확인)", "하 (조립형)", "선개발"],
    ["베트남 캐주얼", "로드샵 + 컨세션", "상 (보유 레시피)", "상 (참고 매장 리뷰 48건)", "중상 (장시간 육수)", "2차"],
    ["온기정", "기존 매장 전환형", "중 (리뉴얼 진행)", "중 (솥밥 성장기 후반)", "중상 (메뉴 16종)", "별도 트랙"],
    ["이북삼계탕", "컨세션 전용형", "하 (확인 필요)", "하 (확인 필요)", "중 (장시간 조리)", "3차 검토"],
  ], L, 1.8, CW, [1.35, 1.95, 1.85, 1.95, 1.5, 1.13], { fontSize: 10, rowH: 0.47 });
  textBox(s, L, 5.65, CW, 0.7, [
    { t: "베트남은 노하우와 고객 근거가 높으나 창희옥과 점심 1인 국물 수요가 겹쳐 2차로 둠", b: true, s: 10.5, after: 2 },
    { t: "마르쉐 키친은 선개발해 두고 백화점 리뉴얼 요청 시 직영 1호점 오픈(개발 3개월)", b: true, s: 10.5 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "1차 3개, 2차 1개, 선개발 1개, 별도·3차 검토 2개");
}

// ---------- 3. 1차 포트폴리오 구조 ----------
{
  const s = newSlide("부록 4. 1차 포트폴리오 비교", "고객, 시간대, 객단가는 엑셀 TPO 행(빈칸 보완 포함). 공용 원재료는 엑셀 메뉴에서 뽑은 판단. 메뉴 개발 담당은 조직 확정안(2026-12-07): 한식·일식 개발자 1명, 양식·패스트캐주얼 개발자 1명. 창희옥 시제품은 사업부장 주관(v10). 브랜드별 전담 조직, 재무·인사·구매 공유는 2026-12-17 사용자 결정.");
  headline(s, "1차 3개 브랜드는 객단가 11,000~14,000원 안에서 고객과 시간대가 나뉘고 돼지고기, 계란 등 원재료가 겹치므로, 구매는 함께 하고 상권은 분리해 출점해야 함");
  table(s, [
    ["구분", "창희옥 (한식)", "퓨전양식 (가칭)", "퓨전일식 (가칭)"],
    ["주 고객", "30~50대 직장인, 주거 고객", "평일 20~30대 1~2인, 주말 가족", "20~30대 직장인, 커플"],
    ["시간대", "점심 식사, 저녁 반주", "점심, 저녁, 주말 모임", "점심 혼밥, 저녁 데이트"],
    ["1호점 상권", "안국·북촌·성수 복합상권", "주거, 대학가, 외곽", "대학가, 번화가"],
    ["객단가", "13,000원", "11,000원", "14,000원"],
    ["대표 메뉴", "1인 돼지김치찌개", "디트로이트 피자 (진입가 목살 스테이크)", "즉석 몬스터 오믈렛 카레 (진입가 함박)"],
    ["확장 채널", "백화점 → 컨세션 1인 메뉴", "백화점 → 컨세션", "백화점 → 컨세션"],
    ["공용 원재료", "돼지고기, 김치, 오징어, 계란", "돼지 목살, 다짐육, 치즈", "돼지고기, 닭, 새우, 계란"],
    ["메뉴 개발", "사업부장 주관 (한식·일식 개발자 지원)", "양식 메뉴 개발자", "한식·일식 메뉴 개발자 (창희옥 오픈 뒤)"],
  ], L, 1.8, CW, [1.45, 2.76, 2.76, 2.76], { fontSize: 10.5, rowH: [0.34, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44, 0.44] });
  textBox(s, L, 5.84, CW, 0.5, [
    { t: "메뉴 개발자 2명이 순서대로 개발, 매장 인력은 브랜드별, 재무·인사·구매는 공유", b: true, s: 11 },
  ], { fill: GRAY, valign: "middle" });
  banner(s, "구매는 공유, 상권은 분리");
}


// ---------- 부록 5~7. 시장 조사 ----------
function marketPage(no, title, notes, head, chartDef, rows, conclusion, bannerText) {
  const s = newSlide("부록 " + no + ". " + title, notes);
  headline(s, head);
  const lw = 4.55, rx = L + lw + 0.25, rw = CW - lw - 0.25;
  barChart(s, L, 1.8, lw, 4.55, chartDef);
  subhead(s, "시장 요점", rx, 1.75, rw);
  table(s, [["항목", "확인 내용"], ...rows], rx, 2.07, rw, [1.25, rw - 1.25], { fontSize: 9, headSize: 9.5, rowH: [0.27, ...rows.map(() => 2.55 / rows.length)] });
  card(s, rx, 4.98, rw, 1.37, "판단", conclusion, RED, { size: 9.5, after: 2 });
  banner(s, bannerText);
}

marketPage(5, "한식 시장 (김치찌개, 오징어, 쭈꾸미)",
  "출처: 공정위 가맹사업 정보공개서 요약 공시(2025 실적), 마이프차·창업도 표기(기준 시점 미표기, 검색 요약), 해수부 수산정보포털, 수협 수산경제연구원 2026 수산경제전망(경향신문 2026-03-03), KMI(한국경제 2026-02-11), 데일리한국 2025-02-27(사위식당). 낙곱새·쭈꾸미 매장 수는 검색 요약 수준이라 참고용. 오징어·쭈꾸미 조사 2026-12-17.",
  "오징어 볶음은 1인 13,000~14,000원 식사형으로 자리 잡았고 쭈꾸미는 국산 생산이 4년에 45% 줄었으므로, 창희옥은 김치볶음을 상시, 쭈꾸미를 제철 한정으로 팔아야 함",
  { title: "찌개·볶음 전문 브랜드 매장 수 (개)", labels: ["백채김치찌개", "명랑부대찌개&낙곱새 *", "배부장찌개", "강순자김치찌개", "해탄 (돌판오징어)", "쭈꾸미도사 *", "개미집 (낙곱새 원조) *"], values: [188, 97, 65, 61, 60, 59, 34], hi: [4], src: "출처: 정보공개서 요약 공시(2025). * 마이프차·창업도 표기, 시점 미표기" },
  [
    ["1인 가격대", "해탄 14,000원, 사위식당 낙곱새 14,000원~, 개미집 1인 12,000원"],
    ["조합 메뉴", "낙곱새, 쭈삼, 오삼두루치기 이미 있음, 이름과 판매 형식이 차별 요소"],
    ["냉동 오징어 소비자가", "kg 15,260원(2021) → 20,108원(2025), 31.8% 상승, 매입가는 구매 견적 확인"],
    ["쭈꾸미 원가", "국산 생산 4,306t(2020) → 2,361t(2024), 국산 산지 kg 6만원 이상"],
  ],
  ["돼지오징어 김치볶음을 시그니처로, 점심 1인 철판·저녁 2인", "원양·수입 냉동 오징어로 규격 고정, 돼지 비중 확대", "쭈꾸미는 3~5월 한정으로 판매량 확인"],
  "찌개 + 김치볶음 상시, 쭈꾸미 제철 한정");

marketPage(6, "피자와 중저가 양식 시장",
  "2024년 피자 가맹점 평균매출 +8.7%(공정위) 같은 반대 신호도 있음. 출처: 피자 프랜차이즈 시장 유로모니터(이코노미스트 2024-01), 피자몰 조각 매장 수(원문 확인), 국내 디트로이트 전문점 메뉴판(모터 시티 등), Emmy Squared 2023 실적(업계 보도), 가성비 패밀리레스토랑 4개국 분석(2026-12), 빗쿠리동키 공식 메뉴(2026-12-15). 피자 시장 조사 2026-12-17.",
  "피자 프랜차이즈 시장은 2017~2022년 40% 줄었고 조각 매장은 3개에서 25개로 늘었으므로, 퓨전양식은 디트로이트 피자를 1인 팬으로 팔고 목살 스테이크와 묶어야 함",
  { title: "피자 프랜차이즈 시장 규모 (조원)", labels: ["2017년", "2022년"], values: [2.0, 1.2], hi: [1], fmt: "0.0", src: "출처: 유로모니터 (이코노미스트 2024-01)" },
  [
    ["수요 이동", "피자몰 조각 매장 3개(2022) → 25개(2026-10)"],
    ["국내 디트로이트", "전문점 2~3인 한 판 15,800~31,900원, 저녁 맥주 매장 중심"],
    ["해외 사례", "Emmy Squared(디트로이트 피자 + 버거) 2023년 24개점, 매출 6,500만달러"],
    ["중저가 양식", "4개국 27개 브랜드 중 성장 3개, 그중 2개가 한국 중저가 양식"],
  ],
  ["대표는 1인 디트로이트 팬 9,900원~ (제안)", "진입가는 목살 스테이크 (소고기 제외)", "굽는 시간 12~15분 → 반쯤 구운 팬 운영 필요"],
  "1인 팬 피자 + 스테이크 세트로 객단가 11,000원");

marketPage(7, "오믈렛과 일본식 카레 시장",
  "출처: 인사이트 2025-08-08(CoCo이찌방야 한국 39개), 잡코리아 NICE 기업정보(쿠산코리아 매출), polle 메뉴(CoCo, 아비꼬, 브릭커리, 스아게), 이투데이 2010-08-11(오므토토마토 23개), 한국경제 2026-06-29(후라토식당 30여 개), 日本食糧新聞 2024-12-02(철판 오므라이스). 국내 철판볶음 카레 전문점은 검색으로 찾지 못함. 카레·오믈렛 조사 2026-12-17.",
  "일본식 카레는 국내 체인이 18년째 운영되나 오믈렛 + 카레 조합과 눈앞 철판 오믈렛(이쿠라)은 이미 있으므로, 퓨전일식은 철판볶음 카레와 사이즈 단계로 차별해야 함",
  { title: "국내 카레·오믈렛 브랜드 매장 수 (개)", labels: ["아비꼬 (공식 표기)", "CoCo이찌방야 (2025-07)", "후라토식당 (2026)", "오므토토마토 (2010)"], values: [124, 39, 30, 23], hi: [3], src: "출처: 각 사 홈페이지, 인사이트, 한국경제, 이투데이" },
  [
    ["카레 체인", "아비꼬 운영사 매출 256억원(2022) → 284억원(2025)"],
    ["조합 메뉴", "CoCo 기본오무카레 10,000원, 브릭커리 함박에그카레 14,900원"],
    ["가격대", "서울 스프카레 13,000~15,000원, 일본식 기본 카레 7,800~7,900원"],
    ["차별 여지", "철판볶음 카레 국내 전문점 없음, 눈앞 철판 오믈렛은 이쿠라(더현대 서울, 2026-10) 운영 중"],
  ],
  ["대표는 몬스터 오믈렛 카레 14,900원~ (제안)", "오믈렛 마감만 눈앞에서, 카레 소스는 미리 생산", "스프 카레는 겨울 수요 → 8~9월 오픈 뒤 첫 성수기"],
  "카레 수요 확인, 차별은 철판볶음 카레");

// ---------- 부록 브랜드 상세 ----------
function aDetail(b, no) {
  const s = newSlide("부록 " + no + ". " + b.name + " 상세", "본문 브랜드 3장의 상세 표. " + (b.n1 || ""));
  headline(s, b.name + "의 개요, 매장 설계, 메뉴 구성, 런칭 일정을 한 장에 정리하고, 세부 값은 1~2월에 확정해야 함");
  const lw = 4.75, rx = L + lw + 0.23, rw = CW - lw - 0.23;
  subhead(s, "브랜드 개요", L, 1.75, lw);
  infoTable(s, b.info, L, 2.07, lw, [0.27, ...b.info.map(() => 0.3)], 9);
  subhead(s, "매장 설계", L, 4.72, lw);
  infoTable(s, b.store, L, 5.03, lw, [0.24, ...b.store.map(() => 0.235)], 8.5);
  subhead(s, "메뉴 구성", rx, 1.75, rw);
  table(s, [["구분", "메뉴"], ...b.menuTable], rx, 2.07, rw, [1.2, rw - 1.2], { fontSize: 9, headSize: 9.5, rowH: [0.27, ...b.menuTable.map(() => Math.min(0.42, 2.18 / b.menuTable.length))] });
  subhead(s, "런칭 일정 (2027)", rx, 4.55, rw);
  table(s, [["시기", "할 일"], ...b.launch], rx, 4.87, rw, [1.2, rw - 1.2], { fontSize: 9, headSize: 9.5, rowH: [0.25, ...b.launch.map(() => 0.27)] });
  banner(s, b.name + " 세부 값 1~2월 확정");
}

aDetail(B1, 8); aDetail(B2, 9); aDetail(B3, 10);
// ---------- 7. 검증과 리스크 ----------
{
  const s = newSlide("부록 11. 검증 지표와 리스크", "1차 검증 지표는 사업전개 전략안 v10 8쪽(판정용 4개). 목표값은 1월 승인. 리스크는 엑셀 분석 의견 시트와 v10 리스크에서 1차 3개 브랜드에 해당하는 것만 추림.");
  headline(s, "파일럿샵 매출이 좋아도 다점포 확장이 부진할 수 있으므로, 6개월 확정 판정을 통과한 브랜드만 유닛 표준화와 백화점 입점을 거쳐 모델샵 전환 뒤 컨세션에 넣어야 함");
  const lw = 4.3, rx = L + lw + 0.2, rw = CW - lw - 0.2;
  subhead(s, "1차 검증 지표", L, 1.78, lw);
  table(s, [
    ["지표", "기준"],
    ["핵심 메뉴 판매 비중", "목표 1월 확정"],
    ["원가+인건비", "60% 이하 (표준 손익 모델)"],
    ["재방문율 (30일, 90일)", "같은 상권 평균 이상"],
    ["영업장이익률 (GOP 30%)", "10% 이상 (표준 손익 모델)"],
  ], L, 2.12, lw, [2.3, lw - 2.3], { fontSize: 10, rowH: 0.42 });
  textBox(s, L, 4.35, lw, 2.0, [
    { t: "판정 방식", s: 11, after: 3 },
    { t: "3개월 중간 판정 통과 시 확장 매장 계약 착수", b: true, s: 10, after: 2 },
    { t: "6개월 확정 판정 통과 시 유닛 표준화, 백화점 입점", b: true, s: 10, after: 2 },
    { t: "1개 미달은 개점 연기, 2개 이상 미달은 콘셉트 전환 또는 중단", b: true, s: 10, c: RED },
  ], { fill: GRAY, valign: "middle" });
  subhead(s, "1차 브랜드 리스크와 대응", rx, 1.78, rw);
  table(s, [
    ["리스크", "대응"],
    ["디트로이트 피자 국내 전문점 확장 사례 없음", "1인 팬·조각으로 진입, 스테이크 세트로 객단가 보완"],
    ["핫플레이스 1호점 줄에 방문객 효과가 섞임", "오피스 점심 재방문율을 따로 집계해 판정"],
    ["메뉴 수 과다 (퓨전일식 20종)", "대표 메뉴 1종, 오픈 메뉴 축소"],
    ["오믈렛 시연 숙련 의존", "시연 공정 매뉴얼화, 소스 반조리"],
    ["김치찌개는 따라 하기 쉬움", "매장 김치 숙성으로 맛 차별화"],
    ["파일럿샵 초기 손실, 퓨처랩 비용이 전사 영업이익 50억에 부담", "점포별 투자·손실 상한 사전 승인, 월 손익 점검"],
  ], rx, 2.12, rw, [2.75, rw - 2.75], { fontSize: 9.5, headSize: 10, rowH: [0.3, 0.62, 0.5, 0.5, 0.5, 0.5, 0.62] });
  banner(s, "랜드마크 → 백화점 → 컨세션 → 로드샵 → 가맹");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
