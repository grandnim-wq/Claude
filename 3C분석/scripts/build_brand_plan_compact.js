// 아모제 퓨처랩 신규 브랜드 사업계획 (회장 브리핑, 2026-12-23) 생성 스크립트
// 본문은 도표·사진 위주, 부록은 표와 상세. 브랜드별 본문 3장: 콘셉트와 시장 근거, 매장 이미지, 메뉴. 회색 점선 상자는 사진 자리
// v3 원칙: 상위 전략(배경, 미션, 역할, 포트폴리오) 먼저, 3단계 검증, 표준 모델과 손익 양식, 쉬운 보고서 문장(writing-craft rules-ko.md 8장)
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "25_퓨처랩_신규브랜드_사업계획_보고용.pptx";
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
// ---------- 1. 표지 ----------
{
  const s = pres.addSlide({ masterName: "COVER" });
  s.addText("퓨처랩 신규 브랜드 사업계획 (보고용)", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("랜드마크 매장, 유닛 표준화, 사업 확장", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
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
  headline(s, "우량 점포는 많으나 이를 대표하는 랜드마크 브랜드가 필요하므로, 랜드마크가 될 1호점 3개 브랜드를 기획해 로드샵으로 열고 백화점 입점과 컨세션 포트폴리오가 될 브랜드로 키워야 함");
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
  [["대표하는 랜드마크 브랜드", "백화점, 컨세션 매장 자리를 이미 운영 중", "그 자리에 넣을 자사 대표 브랜드가 과제", NAVY],
   ["백화점의 리뉴얼 요청", "기존 델리 매장 자리가 대상", "넣을 브랜드가 있어야 자리를 지킴", RED],
   ["2028 스케일업", "2027년은 런칭과 운영, 2028년부터 확장", "2027년에 열어야 2028년에 넣음", NAVY]].forEach((t, i) => {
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
  headline(s, "경쟁 브랜드가 이미 수요를 보여 준 메뉴에 1인 가격과 손님 앞 조리 장면을 더하므로, 세 브랜드는 시그니처 메뉴 한 장면으로 1호점 대기 줄을 만들어야 함");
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
  const st = [["오픈 전 4주\n시딩", ["시그니처 메뉴 촬영 컷, 숏폼", "인스타그램 티징, 지역 커뮤니티", "네이버 플레이스, 카카오맵 등록"]],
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
    ["마케팅", "바이럴\n리뷰관리", ["오픈 전 시그니처 메뉴 촬영, SNS 시딩", "네이버 플레이스, 카카오맵 리뷰 관리", "인플루언서, 체험단 (중간 판정 뒤)", "리뷰, 재방문, 대기시간 지표 분석"]],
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

pageWhyNow();

// ==================== 요약 1. 사업 개요 ====================
{
  const s = newSlide("1. 사업 개요", "출처: 이익 우선, 전사 플랫폼, 2027 빌드업 → 2028 확장(올림픽 전략 2028~2031)은 2027 경영계획. 4단계 순서는 사용자 지시(2026-12-17). 표준 손익 모델(원가+인건비 60%, GOP 30%, 영업장이익 10%)은 회장 임원 교육 자료 17쪽. 가맹은 직영 1년 운영 뒤 정보공개서 등록. 말로 덧붙일 문장: 측정 없이 관리 없고 기준 없이 관리 없으므로, 파일럿샵 3곳은 표준 손익 모델로 판정하고 통과한 브랜드만 다음 단계로 넘김.");
  headline(s, "2027 경영계획의 이익 우선 원칙에 따라, 1호점을 랜드마크 매장으로 만들고 표준 손익 모델을 통과한 브랜드만 백화점, 컨세션, 로드샵, 가맹 순으로 넓혀야 함");
  headerBox(s, L, 1.8, 1.75, 0.62, "2027 경영계획", NAVY, 12.5);
  [["이익이 매출에 우선", "영업장이익률 미달 시 확장 안 함"], ["퓨처랩 = 전사 플랫폼", "브랜드·메뉴 개발, 표준 레시피"], ["2027 런칭 → 2028 스케일업", "경영계획: 2027 빌드업, 2028 확장"]].forEach((t, i) => {
    const x = 2.4 + i * 2.65, w = 2.55 + (i === 2 ? 0.03 : 0);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.8, w, h: 0.62, fill: { color: WHITE }, line: { color: NAVY, width: 1 } });
    bigText(s, x, 1.83, w, 0.32, t[0], 12.5, NAVY);
    bigText(s, x, 2.13, w, 0.26, t[1], 9.5, MID);
  });
  const st3 = [
    ["현재", "들르는 매장", "입지가 손님을 데려옴", "공항, 백화점 우량 입지와 운영 역량", "7F7F7F"],
    ["2027 런칭·운영", "찾아오는 브랜드", "메뉴가 손님을 데려옴", "재는 것: 핵심 메뉴 판매 비중, 대기시간", NAVY],
    ["2028~ 스케일업", "다시 찾는 팬덤", "손님이 손님을 데려옴", "재는 것: 재방문율 30일·90일, 추천", RED],
  ];
  const sw3 = (CW - 0.3) / 3;
  st3.forEach((v, i) => {
    const x = L + i * (sw3 + 0.15);
    chevron(s, x, 2.6, sw3 + (i < 2 ? 0.2 : 0), 0.45, v[0], 13, v[4]);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 3.1, w: sw3, h: 1.82, fill: { color: WHITE }, line: { color: v[4], width: i === 2 ? 2 : 1.25 } });
    bigText(s, x, 3.16, sw3, 0.55, v[1], 21, v[4]);
    bigText(s, x, 3.72, sw3, 0.34, v[2], 12.5, BLACK);
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.1, y: 4.2, w: sw3 - 0.2, h: 0.6, fill: { color: GRAY }, line: { color: GRAY } });
    bigText(s, x + 0.1, 4.2, sw3 - 0.2, 0.6, v[3], 10.5, i === 0 ? MID : v[4]);
  });
  headerBox(s, L, 5.1, 1.75, 1.25, "확장 판정 기준\n표준 손익 모델", NAVY, 12);
  [["60%", "원가+인건비 이하", NAVY], ["30%", "GOP", NAVY], ["10%", "영업장이익률 이상", RED]].forEach((t, i) => {
    const x = 2.4 + i * 2.64;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 5.1, w: 2.54, h: 1.25, fill: { color: GRAY }, line: { color: NAVY, width: 1 } });
    bigText(s, x, 5.15, 2.54, 0.75, t[0], 36, t[2]);
    bigText(s, x, 5.9, 2.54, 0.35, t[1], 11.5, BLACK);
  });
  banner(s, "측정하고 통과한 브랜드만 확장, 미달 브랜드는 넓히지 않음");
}

// ==================== 요약 2. 브랜드와 우선순위 ====================
{
  const s = newSlide("2. 브랜드와 우선순위", "출처: 백채김치찌개 188개(공정위 정보공개서 요약 공시, 2025 실적). 피자몰 조각 매장 3개(2022) → 25개(2026-10). CoCo이찌방야 한국 39개(2025-07, 인사이트 2025-08-08). 공항 T1 피자·파스타 매장 없음(인천공항 공식 안내). 객단가와 오픈 시기는 사용자 결정(2026-12-17). 말로 덧붙일 문장: 베트남은 창희옥과 점심 1인 국물 수요가 겹쳐 2차, 마르쉐 키친은 백화점 요청이 오면 바로 열 수 있게 개발만 먼저 해 둠.");
  headline(s, "김치찌개, 조각 피자, 일본식 카레 수요가 매장 수로 확인되므로, 창희옥, 퓨전양식, 퓨전일식을 1차로 3~9월 순차 오픈하고 나머지는 2차와 선개발로 나눠야 함");
  const cards = [
    ["1차 ① 창희옥", "한식  |  로드샵  |  안국·북촌·성수", "188개", "백채김치찌개 매장 수 (2025 공시)", "퓨처랩 개발 경험, 개발 3개월", "1인 돼지김치찌개", "13,000원", "2027년 3~4월"],
    ["1차 ② 퓨전양식 (가칭)", "퓨전양식  |  로드샵  |  주거·대학가", "3 → 25개", "피자몰 조각 매장 수 (2022 → 2026.10)", "공항 T1 피자·파스타 매장 없음", "1인 디트로이트 팬 피자", "11,000원", "2027년 5~6월"],
    ["1차 ③ 퓨전일식 (가칭)", "퓨전일식  |  로드샵  |  대학가·번화가", "39개", "CoCo이찌방야 한국 매장 수 (2025.07)", "아모제 오므토토마토 운영 경험", "즉석 몬스터 오믈렛", "14,000원", "2027년 8~9월"],
  ];
  cards.forEach((c, i) => {
    const x = L + i * 3.29, w = 3.15;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.8, w, h: 3.3, fill: { color: WHITE }, line: { color: NAVY, width: 1.25 } });
    headerBox(s, x, 1.8, w, 0.45, c[0], i === 0 ? RED : NAVY, 14);
    bigText(s, x, 2.27, w, 0.28, c[1], 9.5, MID);
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.12, y: 2.58, w: w - 0.24, h: 1.15, fill: { color: GRAY }, line: { color: GRAY } });
    bigText(s, x + 0.12, 2.6, w - 0.24, 0.72, c[2], i === 1 ? 34 : 38, NAVY);
    bigText(s, x + 0.12, 3.32, w - 0.24, 0.36, c[3], 9.5, BLACK);
    bigText(s, x + 0.12, 3.78, w - 0.24, 0.38, c[4], 10.5, BLACK);
    [["대표 메뉴", c[5]], ["객단가", c[6]], ["오픈", c[7]]].forEach((r, k) => {
      const yy = 4.2 + k * 0.3;
      s.addShape(pres.shapes.RECTANGLE, { x: x + 0.12, y: yy, w: 0.95, h: 0.27, fill: { color: NAVY }, line: { color: NAVY } });
      bigText(s, x + 0.12, yy, 0.95, 0.27, r[0], 9.5, WHITE);
      bigText(s, x + 1.1, yy, w - 1.25, 0.27, r[1], 10.5, k === 2 ? RED : BLACK);
    });
  });
  headerBox(s, L, 5.25, 1.45, 1.1, "다음 순서\n1차 뒤 착수", NAVY, 12);
  [["2차", NAVY, "베트남 캐주얼", "2027 하반기 기획, 상권 분리"], ["선개발", RED, "마르쉐 키친", "백화점 리뉴얼 요청 시 직영 1호점"], ["후순위", "7F7F7F", "온기정", "솥밥·철판"], ["3차 검토", "7F7F7F", "이북삼계탕", "2028 검토"]].forEach((t, i) => {
    const x = 2.1 + i * 2.06;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 5.25, w: 2.0, h: 1.1, fill: { color: GRAY }, line: { color: "BFBFBF" } });
    headerBox(s, x, 5.25, 2.0, 0.28, t[0], t[1], 10);
    bigText(s, x, 5.56, 2.0, 0.36, t[2], 13, BLACK);
    bigText(s, x + 0.05, 5.92, 1.9, 0.4, t[3], 9.5, MID);
  });
  banner(s, "브랜드마다 시그니처 메뉴 1종으로 로드샵에서 먼저 검증");
}

pageEdge("3. 경쟁력과 랜드마크 장치");
// ---------- 본문 브랜드 3장 (사진, 도표 위주) ----------
function vConcept(b) {
  const s = newSlide(b.title, b.n1);
  headline(s, b.h1);
  photo(s, L, 1.8, 4.3, 4.55, b.hero[0], b.hero[1]);
  const rx = L + 4.5, rw = CW - 4.5;
  bigText(s, rx, 1.78, rw, 0.5, b.name, 24, NAVY, "left");
  bigText(s, rx, 2.26, rw, 0.3, b.cat, 10.5, MID, "left");
  bigText(s, rx, b.story ? 2.52 : 2.56, rw, b.story ? 0.3 : 0.36, b.slogan, 12.5, BLACK, "left");
  if (b.story) bigText(s, rx, 2.8, rw, 0.26, b.story, 10, NAVY, "left");
  const kw = (rw - 0.2) / 3;
  b.kpi.forEach((k, i) => kpi(s, rx + i * (kw + 0.1), b.story ? 3.1 : 3.0, kw, b.story ? 0.8 : 0.85, k[0], k[1], i === 1 ? RED : NAVY));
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
[B1, B2, B3].forEach(b => { vConcept(b); vStore(b); vBoard(b); });
// ---------- 본문 5. 마르쉐 키친 선개발 트랙 ----------
{
  const s = newSlide("5. 마르쉐 키친 선개발 트랙", "사용자 지시(2026-12-17): 마르쉐 키친은 업무 우선순위상 후순위. 백화점이 기존 시티마르쉐, 밀리언즈, 카페아모제를 식상하다며 리뉴얼하거나 빼라고 할 때 바로 넣을 수 있게 선개발만 해 둠. 기획, 런칭, 직영 1호점 운영은 퓨처랩. 1호점은 백화점 매장에서 시작. 인큐베이팅으로 유닛을 표준화한 뒤 다른 컨세션 매장 리뉴얼, 신규 입점은 컨세션사업본부 역할이고 오픈 세팅은 퓨처랩이 맡음. 2026-12-07의 '로드샵 직영, 가맹은 퓨처랩' 목표를 대체함. 콘셉트는 보울, 멕시칸 보울 패스트캐주얼(2026-12-04 확정), 개발 기간 3개월은 엑셀 기준.");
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


pageMega1("6. 메가프랜차이즈 트랙");
pageMega2("6. 메가프랜차이즈 트랙");
pageMarketing("7. 1호점 오픈 마케팅");
pageInvest("8. 투자와 수익 (목표)");
pageSalesBasis("8. 투자와 수익 (목표)");
pageFund("8. 투자와 수익 (목표)");
pagePL("8. 투자와 수익 (목표)");

// ==================== 요약 3. 실행 플랜과 필요 리소스 ====================
{
  const s = newSlide("9. 실행 플랜과 필요 리소스", "출처: 일정은 사용자 확정(2026-12-17), 1월 기획·2월 확정(2026-12-07). 판정은 오픈 3개월 중간, 6개월 확정. 채용 인원과 시기는 사용자 확정(2026-12-07). 점장·주방 책임자는 오픈 2개월 전 채용. 말로 덧붙일 문장: 한식·일식 개발자는 창희옥 뒤 퓨전일식으로 넘어가고, 양식 개발자는 퓨전양식 전담. 1월 투자 상한 안건에 퓨처랩 비용의 전사 영업이익 계획 반영안을 함께 올림.");
  headline(s, "3개 브랜드를 2~3개월 간격으로 열려면 메뉴 개발자 2명이 1월에 합류해야 하므로, 이번 보고에서 개발 착수와 채용을, 1월에 투자 상한을 승인받아야 함");
  const gx = 2.0, cw = 0.69, y0 = 1.8;
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: y0, w: CW, h: 0.32, fill: { color: NAVY }, line: { color: NAVY } });
  bigText(s, L, y0, 1.45, 0.32, "2027", 11, WHITE);
  for (let m = 1; m <= 12; m++) bigText(s, gx + (m - 1) * cw, y0, cw, 0.32, m + "월", 10.5, WHITE);
  const rows = [
    ["창희옥", [[1, 2, "시제품, 점포 계약", NAVY], [3, 4, "오픈", RED], [5, 10, "중간·확정 판정", "8EA9DB"], [11, 12, "표준화, 백화점 입점", "BFBFBF"]], 2.5],
    ["퓨전양식", [[1, 4, "기획, 개발, 점포 계약", NAVY], [5, 6, "오픈", RED], [7, 12, "중간·확정 판정", "8EA9DB"]], 3.5],
    ["퓨전일식", [[1, 7, "기획, 개발, 점포 계약", NAVY], [8, 9, "오픈", RED], [10, 12, "중간 판정", "8EA9DB"]], 6.5],
    ["2차·선개발", [[10, 12, "마르쉐 키친 선개발, 베트남 기획", "BFBFBF"]], null],
  ];
  rows.forEach((r, k) => {
    const y = 2.17 + k * 0.5;
    s.addShape(pres.shapes.LINE, { x: L, y: y + 0.48, w: CW, h: 0, line: { color: "D9D9D9", width: 0.75 } });
    bigText(s, L, y, 1.45, 0.48, r[0], 11.5, BLACK);
    r[1].forEach(b => {
      const x = gx + (b[0] - 1) * cw, w = (b[1] - b[0] + 1) * cw - 0.04;
      s.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.07, w, h: 0.34, fill: { color: b[3] }, line: { color: b[3] } });
      bigText(s, x, y + 0.07, w, 0.34, b[2], 9.5, (b[3] === "8EA9DB" || b[3] === "BFBFBF") ? NAVY : WHITE);
    });
    if (r[2]) s.addShape(pres.shapes.DIAMOND, { x: gx + (r[2] - 1) * cw - 0.08, y: y - 0.02, w: 0.16, h: 0.16, fill: { color: RED }, line: { color: WHITE, width: 0.5 } });
  });
  s.addText("◆ 점장·주방 책임자 채용 (오픈 2개월 전)     |     판정: 오픈 3개월 중간, 6개월 확정     |     1월 기획, 2월 확정", { x: L, y: 4.2, w: CW, h: 0.24, fontFace: F, fontSize: 9.5, bold: true, color: MID, align: "left", margin: 0, isTextBox: true });
  headerBox(s, L, 4.55, 6.37, 0.32, "필요 인력", NAVY, 12);
  [["2명", "메뉴 개발자", "1월", "한식·일식 1, 양식 1"], ["2명", "운영팀장·주방관리", "1~2월", "각 1명"], ["1명", "바이럴 마케팅", "2월", "대표 메뉴 중심"], ["외주", "디자인", "1월 착수", "필요 시 채용"], ["각 1명", "점장·주방 책임자", "오픈 2개월 전", "브랜드별"]].forEach((t, i) => {
    const x = L + i * 1.29;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 4.95, w: 1.21, h: 1.4, fill: { color: GRAY }, line: { color: NAVY, width: 1 } });
    bigText(s, x, 4.98, 1.21, 0.48, t[0], 24, NAVY);
    bigText(s, x, 5.46, 1.21, 0.3, t[1], 10, BLACK);
    bigText(s, x, 5.76, 1.21, 0.26, t[2], 10, RED);
    bigText(s, x, 6.02, 1.21, 0.28, t[3], 8.5, MID);
  });
  headerBox(s, 7.05, 4.55, 3.23, 0.32, "결정 요청", RED, 12);
  textBox(s, 7.05, 4.95, 3.23, 1.4, [
    { t: "이번 보고", c: NAVY, s: 11, after: 1 },
    { t: "3개 브랜드 개발 착수", b: true, s: 10.5, after: 1 },
    { t: "본사 인력 5명 채용", b: true, s: 10.5, after: 3 },
    { t: "1월", c: NAVY, s: 11, after: 1 },
    { t: "2027 투자 15억, 손실 상한", b: true, s: 10.5, after: 1 },
    { t: "판정 기준 (손익분기, 지표 목표값)", b: true, s: 10.5 },
  ], { border: RED, borderW: 1.5, valign: "middle" });
  banner(s, "2027년 2월까지 사업부장 포함 6명으로 3개 브랜드 준비");
}

pageOrgChart("10. 조직과 업무분장");
pageDuties("10. 조직과 업무분장");
// ---------- 본문 6. 검증 게이트 ----------
{
  const s = newSlide("11. 검증 기준", "영업장이익률 10%와 GOP 30%는 회장 임원 교육 자료(뉴스타트 프로젝트, 2026-12-17)의 아모제 표준 손익 모델(원가+인건비 60%, 제경비 10%, GOP 30%, 임대료 등 20%, 영업장이익 10%). 1차 검증 지표와 판정 시점은 사업전개 전략안 v10 8쪽. 목표값은 1월 승인. 한식 1호점이 판정을 못 넘어도 다른 1차 브랜드는 일정대로 오픈(2026-12-17 사용자 결정). 지표 표와 리스크는 부록 12.");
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
// ---------- 8. 결정 요청 ----------
{
  const s = newSlide("12. 결정 요청 사항", "이번 보고는 2026-12-23 회장 브리핑. 상권과 대표 메뉴는 사용자 위임(2026-12-17)에 따라 판단해 본문에 넣었음(창희옥 안국·북촌·성수 핫플레이스 + 오피스 복합상권, 퓨전일식 대학가·번화가, 퓨전양식 대표 디트로이트 피자). 브랜드명 창희옥은 사용자 확정(2026-12-17).");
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

(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
