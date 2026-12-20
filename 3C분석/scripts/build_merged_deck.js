// 아모제 퓨처랩 신규 브랜드 사업계획 (회장 브리핑, 2026-12-23) 생성 스크립트
// 본문은 도표·사진 위주, 부록은 표와 상세. 브랜드별 본문 3장: 콘셉트와 시장 근거, 매장 이미지, 메뉴. 회색 점선 상자는 사진 자리
// v3 원칙: 상위 전략(배경, 미션, 역할, 포트폴리오) 먼저, 3단계 검증, 표준 모델과 손익 양식, 쉬운 보고서 문장(writing-craft rules-ko.md 8장)
// 실행: NODE_PATH=<pptxgenjs가 설치된 node_modules> node build_strategy_deck.js <출력경로> [apply_theme.js 경로]
// 양식: F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//       남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호). 서체는 맑은 고딕, 굵게.

const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "32_퓨처랩_사업방향_통합본.pptx";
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

// ---------- 5-1. 장안옥 ----------
const B1 = {
  title: "5. 1차 브랜드 ① 장안옥",
  n1: "브랜드명 장안옥은 사용자 확정(2026-12-17). 엑셀의 '자문밖' 접두어는 자문밖 브랜드 체계와 연결할지 확인 전이라 뺌. 상권: 안국·북촌·성수 핫플레이스 + 오피스 복합상권(2026-12-17 사용자 확정, 자문밖 브랜드 상표·가맹 분석 세션 논의 내용, 2026-12-16 '오피스 상권'을 대체). 근거: 리뷰 인용은 경쟁 매장 리뷰 126건 중 1건(3C 고객 분석), 3.3㎡당 연매출과 이탈률은 공정위 정보공개서 요약 공시(2025 실적, 한식2 포맷 비교 2026-12-16), 가맹점 감소 수치도 같은 출처. 참고 브랜드와 경쟁 브랜드는 엑셀 원문.",
  h1: "백채김치찌개 188개 등 김치찌개 전문 브랜드가 매장형으로 자리 잡았으므로, 장안옥은 점심 1인 돼지김치찌개와 저녁 구이를 함께 파는 로드샵으로 열어야 함",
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
  h2: "점심 1인 찌개와 저녁 구이는 조리 속도와 화구가 다르므로, 장안옥 1호점은 30~40평대 랜드마크 매장에 찌개 화구와 구이 화구를 나눠 설계해야 함",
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
  h3: "점심 1인 찌개, 저녁 2인 구이로 매출이 나뉘므로, 장안옥은 찌개 1만원, 구이 2인 3만원부터로 메뉴판을 짜고 1월 시제품, 2월 계약, 3~4월 오픈으로 준비해야 함",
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
  title: "4. 1차 브랜드 ① 장안옥", name: "장안옥", cat: "한식  |  로드샵  |  안국·북촌·성수 복합상권",
  slogan: "점심엔 김치찌개 한 그릇, 저녁엔 김치구이 한 판", kpiMenu: "1인 돼지김치찌개",
  story: "세계관 (제안): 자문밖을 나서면 만나는 김치찌개 집, 장안옥",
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
// 상권 판단 반영 (사용자 위임 2026-12-17): 장안옥 오피스(12-16 결정), 2호점은 안국·북촌·성수 같은 외지인 상권에서 검증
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
  h: "점심 1인 찌개로 객수를 만들고 저녁 2인 구이로 객단가를 올리므로, 장안옥 메뉴는 시그니처 1종과 구이 3종, 사이드 4종으로 묶어 객단가 13,000원을 맞춰야 함",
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
  s.addText("퓨처랩 사업 방향", { x: 1.0, y: 2.45, w: 9.05, h: 0.85, fontFace: F, fontSize: 34, bold: true, color: BLACK, align: "right", valign: "bottom", margin: 0, isTextBox: true });
  s.addShape(pres.shapes.LINE, { x: 1.0, y: 3.42, w: 9.05, h: 0, line: { color: BLACK, width: 1.5 } });
  s.addText("FOR 아모제 외식 브랜드", { x: 1.0, y: 3.6, w: 9.05, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: BLACK, align: "right", valign: "middle", margin: 0, isTextBox: true });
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


// ==================== 상무 보고 1차 자료: 퓨처랩 사업 방향 (2026-12-20 사용자 지시) ====================
function imgOr(file, label) {
  return require("fs").existsSync(require("path").join(IMG_DIR, file)) ? { img: file, cap: "" } : label;
}

// ---------- E1. FOR 아모제 외식 브랜드 ----------
{
  const s = newSlide("1. FOR 아모제 외식 브랜드", "구성은 사용자 지시(2026-12-20): 자사 랜드마크 브랜드가 필요한 이유, 전개 방향(2027 브랜드 기획 → 직영 1호점 오픈 → 백화점 식당가 입점 → 컨세션 다브랜드 포트폴리오 활용 → 2028 직영 확장 또는 가맹사업 전개 검토). 백화점의 델리 매장 리뉴얼 요청은 사용자 확인(2026-12-17). 가맹사업은 직영 1년 운영 뒤 정보공개서 등록이 필요.");
  headline(s, "아모제는 백화점과 컨세션에 우량 점포가 많으나 이를 대표하는 자사 랜드마크 브랜드가 필요하므로, 2027년에 브랜드를 기획해 직영 1호점을 열고 백화점, 컨세션으로 넓혀야 함");
  subhead(s, "1) 자사 랜드마크 브랜드가 필요한 이유", L, 1.78, CW);
  const tw = (CW - 0.3) / 3;
  [["우량 점포를 대표할 브랜드", "백화점, 컨세션 매장 자리를 이미 운영 중", "그 자리에 넣을 자사 대표 브랜드가 과제", NAVY],
   ["백화점의 리뉴얼 요청", "기존 델리 매장 자리가 대상", "넣을 브랜드가 있어야 자리를 지킴", RED],
   ["컨세션 입찰 포트폴리오", "입찰에 내세울 검증된 자사 브랜드", "다브랜드 포트폴리오로 경쟁력 확보", NAVY]].forEach((t, i) => {
    const x = L + i * (tw + 0.15);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.15, w: tw, h: 1.5, fill: { color: WHITE }, line: { color: t[3], width: 1.25 } });
    bigText(s, x, 2.2, tw, 0.52, t[0], 15, t[3]);
    bigText(s, x + 0.08, 2.74, tw - 0.16, 0.4, t[1], 10, BLACK);
    bigText(s, x + 0.08, 3.16, tw - 0.16, 0.4, t[2], 10.5, t[3]);
  });
  subhead(s, "2) 전개 방향", L, 3.86, CW);
  const sw = CW / 5;
  [["2027 브랜드 기획", "5개 방향", "시그니처 메뉴 개발"], ["직영 1호점 오픈", "로드샵", "랜드마크 매장으로 운영"], ["백화점 식당가 입점", "판정 통과 브랜드", "자사 입점 자리 활용"], ["컨세션 포트폴리오", "다브랜드로 활용", "자사 사업장, 입찰"], ["2028 확장", "직영 확장", "또는 가맹사업 전개 검토"]].forEach((v, i) => {
    const x = L + i * sw;
    chevron(s, x, 4.24, sw + (i < 4 ? 0.06 : 0), 0.7, v[0], 12.5, i === 0 ? RED : NAVY);
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.04, y: 5.02, w: sw - 0.12, h: 1.28, fill: { color: GRAY }, line: { color: GRAY } });
    bigText(s, x + 0.04, 5.08, sw - 0.12, 0.5, v[1], 12, i === 4 ? RED : NAVY);
    bigText(s, x + 0.06, 5.62, sw - 0.16, 0.6, v[2], 10, BLACK);
  });
  banner(s, "2027 브랜드 기획과 직영 1호점, 2028 확장");
}

// ---------- E2. 5개 사업 방향 ----------
{
  const s = newSlide("2. 5개 사업 방향", "5개 방향은 사용자 지시(2026-12-20): 자체 한식 브랜드(브랜드명 창희옥에서 장안옥으로 수정), 자체 양식 브랜드(피자, 파스타, 함박스테이크), 기존 브랜드 리뉴얼 2건(오므토토마토는 디어브로스 형태, 카페아모제는 패스트캐주얼 마르쉐 키친), 프랜차이즈 가맹점 운영(베트남 프랜차이즈 가맹점 운영 뒤 자사 브랜드 기획과 런칭). 묶음별 성격(투자 5억 랜드마크 1호점, 기존 자산 활용, 운영 노하우 습득)은 방향 논의 자료(2026-12-18)에서 가져옴. 사진은 참고 브랜드 컷(삼산회관, 피자덕후, DEARBROS, Soul Origin, 쌀국수 참고 컷).");
  headline(s, "퓨처랩은 자체 브랜드 2개, 기존 브랜드 리뉴얼 2개, 프랜차이즈 가맹점 운영 1개의 5개 방향으로 아모제 외식 브랜드 포트폴리오를 만들어야 함");
  const gap = 0.12, cw = (CW - gap * 4) / 5, y0 = 1.82;
  const groups = [["자체 브랜드", RED, 0, 2, "파일럿샵 투자 5억, 랜드마크 1호점"], ["기존 브랜드 리뉴얼", NAVY, 2, 2, "기존 자리, 레시피, 운영 인력 활용"], ["가맹점 운영", "595959", 4, 1, "운영 노하우 습득"]];
  groups.forEach(g => headerBox(s, L + g[2] * (cw + gap), y0, cw * g[3] + gap * (g[3] - 1), 0.42, g[0], g[1], 12.5));
  const cards = [
    ["①", RED, "web/samsan_spread.jpg", "자체 한식 브랜드", "장안옥", "김치찌개, 김치구이"],
    ["②", RED, "web/pizzaduck_udae_3.jpg", "자체 양식 브랜드", "브랜드명 미정", "피자, 파스타, 함박스테이크"],
    ["③", NAVY, "db_dish.jpg", "퓨전양식", "오므토토마토 리브랜딩", "디어브로스 형태: 눈앞 조리, 일본 카레"],
    ["④", NAVY, "web/soul_store.jpg", "패스트캐주얼", "마르쉐 키친 (카페아모제 교체)", "주문하면 바로 담아 주는 샐러드, 샌드위치"],
    ["⑤", "595959", "web/ref_pho.jpg", "베트남 프랜차이즈", "가맹점 운영", "운영 뒤 자사 브랜드 기획, 런칭"],
  ];
  cards.forEach((c, i) => {
    const x = L + i * (cw + gap), y = y0 + 0.5;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: cw, h: 3.36, fill: { color: WHITE }, line: { color: c[1], width: 1.25 } });
    photo(s, x + 0.06, y + 0.06, cw - 0.12, 1.5, imgOr(c[2], c[3]), "");
    bigText(s, x, y + 1.6, cw, 0.4, c[0] + " " + c[3], 12.5, c[1]);
    bigText(s, x + 0.05, y + 2.0, cw - 0.1, 0.56, c[4], 11.5, BLACK);
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.08, y: y + 2.6, w: cw - 0.16, h: 0.68, fill: { color: GRAY }, line: { color: GRAY } });
    bigText(s, x + 0.1, y + 2.6, cw - 0.2, 0.68, c[5], 9.5, BLACK);
  });
  groups.forEach(g => {
    const x = L + g[2] * (cw + gap), w = cw * g[3] + gap * (g[3] - 1);
    s.addShape(pres.shapes.RECTANGLE, { x, y: y0 + 3.96, w, h: 0.54, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
    bigText(s, x, y0 + 3.96, w, 0.54, g[4], 10.5, g[1] === "595959" ? BLACK : g[1]);
  });
  banner(s, "자체 브랜드 2개, 리뉴얼 2개, 가맹점 운영 1개");
}

// ---------- E3. 5개 방향 선정 이유 (요약) ----------
{
  const s = newSlide("3. 5개 방향 선정 이유", "선정 이유는 사용자 지시(2026-12-20). 매장 수: 백채김치찌개 188개, 정통집 73개(가맹 67, 직영 6)는 정보공개서 집계 사이트(2025년 말 기준, 공정위 원문 미확인). 애슐리퀸즈 59점(2022) → 116점, 코지하우스 정보공개서 49점 → 85점은 4개국 패밀리레스토랑 분석(2026-11). 아비꼬 100개 안팎, CoCo이찌방야 40개는 오믈렛·카레 시장 조사(2026-12-17). Soul Origin 178개(2026-09), SCF 8개 → 50개(예정), 미분당 가맹점 111개 → 165개는 각 조사 파일. 삼산회관과 피자덕후·피자힙 수치는 사용자 제공.");
  headline(s, "5개 방향은 수요가 확인된 시장, 퓨처랩이 가진 노하우, 아모제가 가진 자리가 만나는 곳에서 골랐으므로, 방향마다 시장 현황과 성공 사례를 근거로 추진해야 함");
  const T = (t, c) => ({ t, c });
  table(s, [
    ["방향", "선정 이유", "시장 현황", "핵심 노하우, 사례"],
    [T("① 자체 한식\n장안옥", RED), "한국인의 소울푸드 김치, 구매 주기가 짧은 김치 요리", "백채김치찌개 188개, 정통집 73개 (2025년 말)", T("삼산회관: 17평 월매출 1.3억, 150호점 출점", RED)],
    [T("② 자체 양식", RED), "중저가 패밀리레스토랑 시장에 포지셔닝", "애슐리퀸즈 59 → 116점, 코지하우스 49 → 85점", T("피자덕후·피자힙: 방송 9회, 2층 20평 월매출 2.2억", RED)],
    ["③ 오므토토마토\n리뉴얼", "손님 앞 퍼포먼스(디어브로스)와 일본 카레 접목", "카레는 아비꼬, CoCo 2강. 오므라이스 단독 수요는 작음", "이름만 남기거나 이름도 교체 검토"],
    ["④ 카페아모제\n리뉴얼", "포장해 둔 델리에서 주문하면 바로 담아 주는 델리로", "Soul Origin 178개 (호주, 몰 기반)", "백화점 입점 자리, 델리 운영 인력"],
    [T("⑤ 메가프랜차이즈\n베트남", MID), "도입기 유망 브랜드를 먼저 잡아 가맹점으로 운영", "SCF 8 → 50개 (예정), 미분당 111 → 165개", "운영 뒤 자체 브랜드화 또는 공간임대 협력"],
  ], L, 1.85, CW, [1.6, 2.9, 2.75, 2.48], { fontSize: 10.5, headSize: 11, rowH: [0.42, 0.78, 0.78, 0.78, 0.78, 0.78] });
  banner(s, "시장 수요, 퓨처랩 노하우, 아모제의 자리가 만나는 5곳");
}

// ---------- 방향별 1장: 선정 이유, 시장 현황, 사례, 투자·리스크·논의 포인트 ----------
const STRIPS = {
  "3-1. 자체 한식 브랜드: 장안옥": ["파일럿샵 5억, 30~40평대, 안국·북촌·성수, 2027년 4월 오픈", "핫플레이스 1층 점포 확보 일정, 계약이 늦으면 오픈도 밀림", "1호점 상권과 점포 계약 시점 (2월)"],
  "3-2. 자체 양식 브랜드": ["파일럿샵 5억, 40~50평대, 2027년 6~7월 오픈", "국내 디트로이트 전문점 확장 사례 없음", "미국식 분식집 콘셉트로 갈지, 피자 전문점으로 좁힐지"],
  "3-4. 기존 브랜드 리뉴얼: 오므토토마토": ["대상 점포 확정 뒤 산정, 2027년 하반기 기획, 2028년 오픈", "즉석 조리는 숙련 인력에 기댐", "이름(오므토)만 남길지, 이름도 바꿀지"],
  "3-5. 기존 브랜드 리뉴얼: 카페아모제": ["기존 자리 리뉴얼, 백화점 요청 시 1호점 전환", "당일 제조 폐기율, 국내 샐러드 델리는 확장이 더딤", "백화점 1곳에서 폐기율부터 검증, 주관 조직"],
  "3-6. 메가프랜차이즈: 베트남 프랜차이즈": ["가맹 창업비 1억~1.9억, 계약 뒤 3~4개월에 오픈", "본부 마진을 빼면 영업장이익 10% → 5.6~7.1% (계산)", "후보 브랜드(미분당, 반포식스)와 첫 컨세션 사업장"],
};
function whyPage(d) {
  const s = newSlide(d.title, d.note + " 하단의 투자와 시기, 리스크, 논의 포인트는 방향 논의 자료(2026-12-18)에서 가져옴.");
  headline(s, d.h);
  const y0 = 1.8, lw = 3.0, yEnd = 5.4;
  photo(s, L, y0, lw, 1.85, d.photo, "");
  headerBox(s, L, y0 + 1.93, lw, 0.34, "선정 이유", NAVY, 11.5);
  textBox(s, L, y0 + 2.27, lw, yEnd - (y0 + 2.27), d.why.map((t, i) => ({ t, b: true, s: 10.5, after: i < d.why.length - 1 ? 4 : 0 })), { border: NAVY, valign: "middle", margin: [3, 6, 3, 6] });
  const mw = (CW - lw - 0.3) / 2, mx = L + lw + 0.15, rx = mx + mw + 0.15;
  const stack = (x, tiles, yTop, color) => {
    const gapT = 0.07, h = (yEnd - yTop - gapT * (tiles.length - 1)) / tiles.length, many = tiles.length >= 4;
    tiles.forEach((t, i) => {
      const y = yTop + i * (h + gapT);
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: mw, h, fill: { color: GRAY }, line: { color: "D9D9D9" } });
      bigText(s, x + 0.05, y + 0.02, mw - 0.1, h * 0.52, t[0], t[0].length > 9 ? 13 : (many ? 15 : 18), color);
      bigText(s, x + 0.08, y + h * 0.52, mw - 0.16, h * 0.44, t[1], many ? 9.5 : 10, BLACK);
    });
  };
  headerBox(s, mx, y0, mw, 0.34, d.mhead, "7F7F7F", 11.5);
  let yM = y0 + 0.42;
  if (d.chart) { barChart(s, mx, yM, mw, 2.2, d.chart); yM += 2.28; }
  if (d.mtiles && d.mtiles.length) stack(mx, d.mtiles, yM, NAVY);
  headerBox(s, rx, y0, mw, 0.34, d.rhead, RED, 11.5);
  stack(rx, d.rtiles, y0 + 0.42, RED);
  const st = STRIPS[d.title], sw = (CW - 0.2) / 3, ys = 5.52, hs = 0.8;
  [["투자와 시기", NAVY], ["리스크", "7F7F7F"], ["논의 포인트", RED]].forEach((c, i) => {
    const x = L + i * (sw + 0.1);
    headerBox(s, x, ys, 0.95, hs, c[0], c[1], 10);
    textBox(s, x + 0.95, ys, sw - 0.95, hs, [{ t: st[i], s: 9.5 }], { border: c[1], valign: "middle", margin: [3, 5, 3, 5] });
  });
  banner(s, d.b);
}
// ---------- 기존 브랜드 리뉴얼 수준: 헤리티지 × 연관성 매트릭스, 리뉴얼 6유형 (2026-12-21 사용자 지시) ----------
function pageRenewLevel() {
  const s = newSlide("3-3. 기존 브랜드 리뉴얼: 리뉴얼 수준", "틀은 사용자 제공 도표와 참고 글(브런치 '브랜드 리뉴얼 ② 上: 언제, 얼마나 바꿀 것인가', 마케티움 소선중, 2026-12-14). 매트릭스는 Aaker의 Brand Relevance 논의를 바탕으로 재구성한 것, 6유형은 핵심 정체성 유지 여부와 변화 강도에 따른 구분. 두 브랜드를 WEAK 칸에 둔 것과 WEAK 칸을 5, 6유형에 연결한 것은 판단(참고 글은 WEAK에 '정체성부터 재정의'라고만 적고 유형과 직접 연결하지 않음). 오므토토마토는 이름만 남기고 모두 바꾸거나(1안) 이름도 바꾸는 것(2안)을 검토한다는 것이 사용자 지시(2026-12-21): 기존 브랜드가 쇠퇴기이고 운영 중인 매장이 사실상 없어 헤리티지를 가져가도 장점이 없음. 1안을 리브랜딩, 2안을 브랜드 교체에 둔 것은 판단. 위치 근거: 오므토토마토는 2010년 23개까지 확장한 뒤 축소(오믈렛·카레 시장 조사 2026-12-17), 카페아모제는 시티마르쉐와 판매 상품이 같고 백화점이 리뉴얼을 요청(사용자 확인). 참고 글은 바꾸는 폭이 클수록 비용과 위험도 커진다고 적음. 정량 지표(인지도, 구매 경험률)로 위치를 확인하는 조사는 하지 않았음.");
  headline(s, "오므토토마토와 카페아모제는 헤리티지와 연관성을 함께 다시 세워야 하는 위치에 있으므로, 리프레시나 리뉴얼보다 변화 폭이 큰 리브랜딩과 브랜드 교체로 가야 함");
  const lw = 4.45, lab = 0.8, cwid = (lw - lab) / 2, y1 = 2.18, h1 = 1.2, h2 = 1.5;
  subhead(s, "1) 헤리티지 × 연관성 매트릭스", L, 1.78, lw);
  bigText(s, L, y1, lab, h1, "헤리티지\n높음", 9.5, MID);
  bigText(s, L, y1 + h1, lab, h2, "헤리티지\n낮음", 9.5, MID);
  const cells = [
    [0, 0, "AGED", "오래됐지만 연결이 약함", "→ 리뉴얼 1순위", "404040", WHITE, WHITE],
    [1, 0, "ICONIC", "오래됐고 지금도 선택됨", "→ 유지, 강화", "BFBFBF", BLACK, BLACK],
    [0, 1, "WEAK", "뿌리도 연결도 약함", "→ 정체성부터 재정의", WHITE, BLACK, RED],
    [1, 1, "TRENDY", "새롭고 지금 인기", "→ 헤리티지 축적 필요", WHITE, BLACK, BLACK],
  ];
  cells.forEach(c => {
    const x = L + lab + c[0] * cwid, y = c[1] === 0 ? y1 : y1 + h1, h = c[1] === 0 ? h1 : h2, weak = c[2] === "WEAK";
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: cwid, h, fill: { color: c[5] }, line: { color: weak ? RED : "7F7F7F", width: weak ? 2 : 0.75 } });
    bigText(s, x, y + 0.05, cwid, 0.32, c[2], 13, c[6]);
    bigText(s, x, y + 0.37, cwid, 0.26, c[3], 9, c[6]);
    bigText(s, x, y + 0.64, cwid, 0.28, c[4], 9.5, c[7]);
    if (weak) ["오므토토마토", "카페아모제"].forEach((b, i) => {
      const tw = (cwid - 0.2) / 2, tx = x + 0.07 + i * (tw + 0.06);
      s.addShape(pres.shapes.RECTANGLE, { x: tx, y: y + 1.02, w: tw, h: 0.36, fill: { color: RED }, line: { color: RED } });
      bigText(s, tx, y + 1.02, tw, 0.36, b, 9, WHITE);
    });
  });
  bigText(s, L + lab, y1 + h1 + h2 + 0.02, cwid, 0.22, "연관성 낮음", 9, MID);
  bigText(s, L + lab + cwid, y1 + h1 + h2 + 0.02, cwid, 0.22, "연관성 높음", 9, MID);
  const rx = L + lw + 0.2, rw = CW - lw - 0.2, T = (t, c) => ({ t, c });
  subhead(s, "2) 브랜드 리뉴얼 전략 6유형", rx, 1.78, rw);
  table(s, [
    ["변화 강도", "전략", "목적", "적용"],
    ["매우 낮음", "① 브랜드 재강화", "자산 유지와 강화", ""],
    ["낮음", "② 브랜드 리프레시", "시각 상징 현대화", ""],
    ["보통", "③ 브랜드 리뉴얼", "자산의 전략적 재설계", ""],
    ["보통", "④ 브랜드 리포지셔닝", "인식 속 위치 이동", ""],
    [T("높음", RED), T("⑤ 리브랜딩", RED), T("새 이름과 상징으로 새 포지션", RED), T("오므토토마토 1안", RED)],
    [T("높음", RED), T("⑥ 브랜드 교체", RED), T("기존 브랜드를 거두고 다른 브랜드로 대체", RED), T("카페아모제, 오므토토마토 2안", RED)],
  ], rx, y1, rw, [0.8, 1.42, 1.56, 1.3], { fontSize: 9.5, headSize: 10, rowH: [0.36, 0.38, 0.38, 0.38, 0.38, 0.46, 0.46] });
  bigText(s, L, 5.12, CW, 0.2, "출처: 브런치 '브랜드 리뉴얼 ② 上' (마케티움 소선중, 2026.12.14), Aaker의 Brand Relevance 논의 재구성. 두 브랜드의 위치와 유형 배정은 판단", 8, MID);
  const bw = (CW - 0.15) / 2;
  [["오므토토마토\n⑤ 또는 ⑥", ["현재: 쇠퇴기, 운영 중인 매장이 사실상 없음", "1안: 이름만 남기고 메뉴, 형식, 상징을 모두 바꿈", "2안: 이름도 바꿔 새 브랜드로 시작"]],
   ["카페아모제\n⑥ 브랜드 교체", ["현재: 백화점의 델리 매장 리뉴얼 요청", "남기는 것: 백화점 입점 자리, 운영 인력", "바꾸는 것: 브랜드(마르쉐 키친), 상품, 판매 방식"]]].forEach((b, i) => {
    const x = L + i * (bw + 0.15);
    headerBox(s, x, 5.38, 1.45, 0.92, b[0], RED, 11);
    textBox(s, x + 1.45, 5.38, bw - 1.45, 0.92, b[1].map((t, k) => ({ t, s: 9.5, after: k < 2 ? 2 : 0 })), { border: RED, valign: "middle", margin: [3, 6, 3, 6] });
  });
  banner(s, "두 브랜드 모두 리브랜딩 또는 브랜드 교체 수준");
}
[
  { title: "3-1. 자체 한식 브랜드: 장안옥", photo: imgOr("web/samsan_spread.jpg", "한 상"),
    h: "김치는 한국인의 소울푸드이고 김치 요리는 구매 주기가 짧으므로, 삼산회관을 기획한 핵심 노하우를 살려 자체 한식 브랜드 장안옥을 가장 먼저 런칭해야 함",
    why: ["김치는 한국인의 소울푸드", "김치 요리는 구매 주기가 짧음", "삼산회관을 기획한 핵심 노하우 활용"],
    mhead: "1) 시장 현황",
    chart: { title: "김치 요리 전문 브랜드 매장 수 (2025년 말, 개)", labels: ["백채김치찌개", "정통집", "배부장찌개", "강순자김치찌개"], values: [188, 73, 65, 61], hi: [0, 1], src: "출처: 정보공개서 집계 (2025년 말)" },
    mtiles: [["연 2.4억, 3.4억", "점포당 평균 매출: 백채김치찌개, 정통집"]],
    rhead: "2) 삼산회관 성공 사례",
    rtiles: [["월매출 1.3억", "17평 매장에서 달성"], ["150호점", "출점"], ["방송 맛집", "줄서는식당, 생방송투데이"]],
    b: "장안옥: 점심 김치찌개, 저녁 김치구이로 첫 런칭",
    note: "선정 이유와 삼산회관 사례(줄서는식당, 생방송투데이 맛집, 17평 월매출 1억 3천, 150호점 출점)는 사용자 제공(2026-12-20, 면적과 월 기준은 같은 날 확인). 정보공개서 집계 사이트 기준 삼산회관 2025년 말 매장 수는 64개(가맹 63, 직영 1)라 150호점은 누적 출점 기준으로 봄. 백채김치찌개 188개(평균 매출 연 2억 4,444만원), 정통집 73개(가맹 67, 직영 6, 평균 매출 연 3억 3,818만원)는 집계 사이트(2025년 말 기준, 공정위 원문 미확인). 배부장찌개 65개, 강순자김치찌개 61개는 공정위 정보공개서 요약 공시(2025 실적). 브랜드명은 창희옥에서 장안옥으로 수정(2026-12-20 사용자). 사진은 참고 매장 컷." },
  { title: "3-2. 자체 양식 브랜드", photo: imgOr("web/pizzaduck_udae_3.jpg", "디트로이트 피자"),
    h: "애슐리퀸즈와 코지하우스가 매장을 늘리며 중저가 패밀리레스토랑 수요를 보여 주므로, 피자덕후·피자힙을 기획한 노하우로 디트로이트 피자와 파스타 중심의 자체 양식 브랜드를 만들어야 함",
    why: ["중저가 패밀리레스토랑 시장에 포지셔닝", "디트로이트 피자, 파스타, 함박스테이크", "피자덕후·피자힙을 기획한 핵심 노하우 활용"],
    mhead: "1) 시장 현황",
    chart: { title: "중저가 양식 브랜드 매장 수 (개)", labels: ["애슐리퀸즈 (2022)", "애슐리퀸즈 (최근)", "코지하우스 (이전 공시)", "코지하우스 (최근 공시)"], values: [59, 116, 49, 85], hi: [1, 3], src: "출처: 4개국 패밀리레스토랑 분석 (2026.11), 정보공개서" },
    mtiles: [["13,900원", "코지하우스 스테이크 진입가"]],
    rhead: "2) 피자덕후·피자힙 성공 사례",
    rtiles: [["방송 9회", "출연"], ["월매출 2.2억", "2층 20평 매장"], ["히트 메뉴 보유", "디트로이트 피자 + 파스타 전문점"]],
    b: "자체 양식: 디트로이트 피자, 파스타, 함박스테이크",
    note: "선정 이유, 메뉴 구성(피자, 파스타, 함박스테이크), 피자덕후·피자힙 사례(방송 9번 출연, 2층 20평 월매출 2억 2천만원, 히트 메뉴 보유)는 사용자 제공(2026-12-20, 월 기준은 같은 날 확인). 2026-12-18 결정(함박은 퓨전일식, 스테이크는 양식)과 달라 이번 지시를 따름. 애슐리퀸즈 59점(2022) → 116점, 코지하우스 정보공개서 49점 → 85점, 스테이크 13,900원은 4개국 패밀리레스토랑 분석(2026-11). 코지하우스 49점의 기준 시점은 확인 필요. 미국식 분식집 콘셉트는 사용자 제안(2026-12-18)으로 검토 중. 사진은 참고 브랜드 컷." },
  { title: "3-4. 기존 브랜드 리뉴얼: 오므토토마토", photo: imgOr("db_front.jpg", "디어브로스"),
    h: "국내 카레 시장은 아비꼬와 CoCo 두 체인이 기본 카레 7천원대로 나눠 갖고 있으므로, 오므토토마토는 디어브로스식 눈앞 조리와 일본 카레를 접목한 업스케일 브랜드로 리브랜딩해야 함",
    why: ["손님 앞 퍼포먼스(디어브로스)를 접목", "일본 카레 시장과 결합", "이름만 남기거나 이름도 바꾸는 수준으로 재편"],
    mhead: "1) 국내 시장 현황",
    chart: { title: "일본식 카레 체인 매장 수 (개)", labels: ["아비꼬 (안팎)", "CoCo이찌방야"], values: [100, 40], hi: [0], src: "출처: 오믈렛·카레 시장 조사 (2026.12)" },
    mtiles: [["오므라이스 단독 수요는 작음", "카레와 묶어 업스케일 브랜드로 시장 선점"]],
    rhead: "2) 새로 만드는 모습 (디어브로스 형태)",
    rtiles: [["눈앞 조리", "손님 앞에서 완성하는 몬스터 오믈렛"], ["사이즈 5단계", "고르는 재미, 객단가 상승"], ["일본 카레 3종", "덮밥, 철판볶음, 스프 카레"]],
    b: "오므토토마토: 퍼포먼스와 일본 카레로 리브랜딩",
    note: "리뉴얼 방향과 시장 판단(카레 시장에 업스케일 브랜드로 선점 가능, 오므라이스 수요는 작음)은 사용자 지시(2026-12-20). 사용자 표현은 '아비꼬 독점 시장'이나 조사상 CoCo이찌방야 40개도 운영 중이라 '두 체인'으로 적음. 아비꼬 100개 안팎, CoCo 40개, 기본 카레 7,800~7,900원은 오믈렛·카레 시장 조사(2026-12-17). 오므라이스 단독 전문점은 2010년대 확장 뒤 축소(오므토토마토 2010년 23개), 성장 브랜드 후라토식당은 규카츠와 묶은 구성(같은 조사, 추론 포함). 디어브로스 사진과 사이즈 5단계는 사용자 현장 자료(2026-11). 2026-12-07 확정(강남점 폐점, 새 상권에서 새 브랜드)과의 관계는 정리 필요." },
  { title: "3-5. 기존 브랜드 리뉴얼: 카페아모제", photo: imgOr("web/soul_store.jpg", "Soul Origin"),
    h: "Soul Origin은 몰 안 소형 매장에서 샐러드와 샌드위치를 팔아 178개로 늘었으므로, 카페아모제는 주문하면 바로 담아 주는 패스트캐주얼 마르쉐 키친으로 리뉴얼해야 함",
    why: ["Soul Origin은 몰 기반으로 178개까지 확장", "샐러드, 샌드위치, 커피를 한 매장에서", "아모제는 백화점, 몰 입점 자리를 이미 보유"],
    mhead: "1) Soul Origin 사업 현황 (호주)",
    mtiles: [["178개", "2011년 1호점 → 2026년, 10년 안 400개 목표"], ["몰 기반", "쇼핑센터 안 소형 매장, 포맷 3종"], ["메뉴 구성", "골라 담는 샐러드, 바게트, 랩, 조식, 커피"]],
    rhead: "2) 리뉴얼 방향",
    rtiles: [["지금", "아침에 만들어 포장해 둔 음식을 고르는 델리"], ["리뉴얼", "하루 여러 차례 조리, 주문하면 바로 담아 줌"], ["고객 접점", "손님과 말을 섞는 매장으로 전환"]],
    b: "포장해 둔 델리에서 바로 담아 주는 델리로",
    note: "리뉴얼 방향(하루 여러 차례 조리, 주문하면 즉시 담아 주는 형태)과 참고 모델은 사용자 지시(2026-12-20). 브랜드명 마르쉐 키친은 가칭. Soul Origin 178개(호주·뉴질랜드, 2026-09), 400개 목표, 포맷(Piccolo, Traditional, Bespoke)과 메뉴는 Soul Origin 조사(2026-12-18, 원문 확인). 국내 샐러드 델리는 확장이 더딤(크리스피 프레시 5년간 13개)이라 백화점 1곳에서 폐기율부터 검증하는 안을 권함(같은 조사). 사진은 Soul Origin 공식 사진." },
  { title: "3-6. 메가프랜차이즈: 베트남 프랜차이즈", photo: imgOr("web/ref_pho.jpg", "쌀국수"),
    h: "도입기 브랜드 중 고매출, 트렌드, 확장성, 지속 가능성을 갖춘 브랜드를 먼저 잡아 가맹점으로 운영하면 노하우가 쌓이므로, 베트남 프랜차이즈부터 메가프랜차이즈 사업을 전개해야 함",
    why: ["도입기 유망 브랜드를 먼저 확보", "가맹점 운영으로 운영 노하우 습득", "첫 대상은 베트남 프랜차이즈"],
    mhead: "1) 브랜드 선정 기준",
    mtiles: [["고매출", "점포당 매출이 확인된 브랜드"], ["트렌드", "외식 시장 도입기의 메뉴와 포맷"], ["확장성", "컨세션, 몰에 들어갈 수 있는 유닛"], ["지속 가능성", "본부와 공급이 안정적인 브랜드"]],
    rhead: "2) 운영 뒤 전개",
    rtiles: [["자체 브랜드화", "운영 노하우로 컨세션 포트폴리오 브랜드 기획"], ["공간임대 협력", "해당 브랜드를 자사 사업장에 유치"], ["SCF 8 → 50개", "타사 브랜드 운영에서 자체 브랜드 9개로 (2026 하반기 예정)"]],
    b: "가맹점 운영 → 자체 브랜드화 또는 공간임대 협력",
    note: "사업 방향(도입기 브랜드를 사전에 잡아 가맹점 운영, 운영하면서 자체 브랜드화하거나 해당 브랜드에 공간임대 협력)과 선정 기준 4가지는 사용자 지시(2026-12-20). SCF 수치는 회사 소개서(2026-07). 베트남 후보: 미분당 가맹점 111개 → 165개(2023말 → 2025말), 월 평균 매출 3,440만원, 반포식스 월 5,997만원(집계 사이트, 공정위 원문 미확인). 본부 마진(업종 평균 차액가맹금 2.9~4.4%)을 빼면 영업장이익 10%가 5.6~7.1%로 줄어든다는 계산이 있어 컨세션 1곳 시범부터 권함(소울오리진·베트남 가맹 조사 2026-12-18). 사진은 참고 컷." },
].forEach((d, i) => { if (i === 2) pageRenewLevel(); whyPage(d); });

// ---------- 5개 방향 비교와 우선순위 ----------
{
  const s = newSlide("4. 5개 방향 비교와 우선순위", "투자 5억은 사용자 지시(2026-12-17 파일럿샵 목표). 리뉴얼 2건의 투자는 대상 점포가 정해져야 산정 가능. 가맹 창업비 1억~1.9억은 집계 사이트 값(점포 보증금, 권리금 별도). 평가는 판단(●는 유리, ◐는 보통, ○는 불리). 본사 인력 부담은 낮을수록 ●. 2027년 안 판정은 6개월 확정 판정이 2027년 안에 끝나는지(장안옥 4월 오픈 시 10월, 자체 양식 6~7월 오픈 시 12월~1월). 권고 순서는 이 표와 일정 검토에 따른 판단. 방향별 리스크는 방향별 장 하단에 적음.");
  headline(s, "5개를 같은 기준으로 놓으면 자체 브랜드 2개는 랜드마크 가능성이, 리뉴얼과 가맹점 운영은 낮은 부담이 강점이므로, 자체 브랜드 2개를 먼저 열고 나머지는 2027년에 준비해야 함");
  const H = t => ({ t, c: RED });
  table(s, [
    ["방향", "투자", "오픈 가능 시기", "수요 근거", "랜드마크 가능성", "본사 인력 부담", "2027년 안 판정", "권고"],
    [H("① 장안옥"), H("5억"), "2027년 4월", "●", "●", "◐", "●", H("1순위, 4월 오픈")],
    [H("② 자체 양식"), H("5억"), "2027년 6~7월", "◐", "●", "○", "◐", H("2순위, 6~7월 오픈")],
    ["③ 오므토토마토", "점포 확정 뒤 산정", "2028년", "◐", "◐", "◐", "○", "2027 기획, 시제품"],
    ["④ 카페아모제", "기존 자리 리뉴얼", "백화점 요청 시", "◐", "○", "●", "○", "선개발"],
    ["⑤ 베트남", "1억~1.9억", "계약 뒤 3~4개월", "◐", "○", "●", "○", "2027 후보 선정, 협의"],
  ], L, 1.85, CW, [1.4, 1.3, 1.25, 0.9, 1.15, 1.15, 1.13, 1.45], { fontSize: 11, headSize: 9.5, rowH: [0.46, 0.6, 0.6, 0.6, 0.6, 0.6] });
  bigText(s, L, 5.36, CW, 0.26, "● 유리   ◐ 보통   ○ 불리   (본사 인력 부담은 낮을수록 ●)", 9.5, MID);
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.72, w: CW, h: 0.6, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, 5.72, CW, 0.6, "2028년 스케일업에 쓸 수 있는 것은 6개월 판정이 끝난 브랜드: 2027년 안에 끝나는 것은 장안옥, 자체 양식 2개", 11, NAVY);
  banner(s, "자체 브랜드 2개 먼저, 리뉴얼과 가맹점 운영은 2027년 준비");
}
// ---------- D9. 2027년 착수 범위 3개 안 ----------
{
  const s = newSlide("5. 2027년 착수 범위 (3개 안)", "투자는 파일럿샵 5억 × 신규 런칭 수(계산). 리뉴얼과 가맹 운영 투자는 대상 점포와 브랜드가 정해진 뒤 산정이라 표에서 '별도 산정'으로 둠. 본사 인력 5명은 사용자 확정(메뉴 개발자 2명, 운영팀장, 주방관리, 바이럴). 3안의 운영팀장 추가는 한 해 3곳 이상 오픈 시 안정화 기간이 겹친다는 판단. 1안 권고는 판단이며 사용자 확정 전.");
  headline(s, "운영팀장 1명으로는 오픈 뒤 안정화 3개월이 겹치지 않게 여는 것이 한계이므로, 2027년은 신규 2개를 런칭하고 나머지 3개는 기획과 협의까지만 하는 1안으로 가야 함");
  const cw = (CW - 0.3) / 3, y0 = 1.82;
  const plans = [
    ["1안 (권고): 신규 2개 런칭", RED, ["런칭: ① 장안옥 4월, ② 자체 양식 6~7월", "선개발: ④ 마르쉐 키친 (백화점 요청 시 오픈)", "준비: ③ 오므토토마토 기획, ⑤ 베트남 후보 선정"], "10억", "5명", "2개", "랜드마크 2개에 집중, 나머지는 2028 오픈"],
    ["2안: 신규 1개 + 리뉴얼 2개", NAVY, ["런칭: ① 장안옥 4월", "리뉴얼: ③ 오므토토마토, ④ 마르쉐 키친", "준비: ② 자체 양식, ⑤ 베트남"], "5억 + 별도", "5명", "1개", "투자는 가장 적음, 랜드마크는 1개"],
    ["3안: 5개 모두 착수", "7F7F7F", ["런칭: ①, ② 신규 2개", "리뉴얼: ③, ④ 하반기", "가맹점 운영: ⑤ 하반기 1곳"], "10억 + 별도", "6명 이상", "2개", "운영팀장 추가 필요, 1호점 관리가 분산"],
  ];
  plans.forEach((p, i) => {
    const x = L + i * (cw + 0.15);
    headerBox(s, x, y0, cw, 0.48, p[0], p[1], 12);
    textBox(s, x, y0 + 0.48, cw, 1.55, p[2].map((t, k) => ({ t, s: 10, after: k < 2 ? 5 : 0 })), { border: p[1], borderW: i === 0 ? 1.5 : 0.75, valign: "middle", margin: [4, 6, 4, 6] });
    [["신규 투자", p[3]], ["본사 인력", p[4]], ["2027년 안 판정", p[5]]].forEach((m, k) => {
      const mw = (cw - 0.1) / 3, mx = x + k * (mw + 0.05);
      s.addShape(pres.shapes.RECTANGLE, { x: mx, y: y0 + 2.12, w: mw, h: 1.0, fill: { color: GRAY }, line: { color: GRAY } });
      bigText(s, mx, y0 + 2.15, mw, 0.3, m[0], 9.5, MID);
      bigText(s, mx, y0 + 2.45, mw, 0.6, m[1], m[1].length > 4 ? 12 : 20, i === 0 ? RED : NAVY);
    });
    bigText(s, x, y0 + 3.2, cw, 0.5, p[6], 10.5, BLACK);
  });
  s.addShape(pres.shapes.RECTANGLE, { x: L, y: 5.72, w: CW, h: 0.6, fill: { color: "D9E2F3" }, line: { color: "D9E2F3" } });
  bigText(s, L, 5.72, CW, 0.6, "신규 투자 = 파일럿샵 5억 × 런칭 수 (보증금 1.5억은 회수 자산)   |   리뉴얼과 가맹점 운영 투자는 대상이 정해진 뒤 산정", 10.5, NAVY);
  banner(s, "1안: 신규 2개 런칭, 3개는 기획과 협의");
}

// ---------- D10. 2027 일정 (1안) ----------
{
  const s = newSlide("6. 2027년 일정 (1안 기준)", "일정은 1안 기준 판단. 장안옥: 1월 상권 확정, 2월 점포 계약, 공사 6~8주, 4월 오픈, 7월 중간 판정, 10월 확정 판정. 퓨전양식: 6~7월 오픈, 12월~2028년 1월 확정 판정. 패스트캐주얼: 상반기 메뉴와 쇼케이스 기획, 백화점 요청 시 오픈. 퓨전일식: 하반기 기획과 시제품, 2028년 오픈. 베트남: 상반기 후보 브랜드 선정, 하반기 협의와 계약, 2028년 컨세션 사업장 오픈. 연도 구조(2027 런칭·운영, 2028 스케일업)는 사용자 지시(2026-12-18).");
  headline(s, "2027년은 런칭과 운영, 2028년은 스케일업의 해이므로, 신규 2개는 상반기에 열어 연말까지 판정을 마치고 리뉴얼과 가맹 운영은 2028년에 바로 열 수 있게 준비해야 함");
  const gx = L + 1.7, gw = CW - 1.7, mw = gw / 12, y0 = 1.85, rh = 0.56;
  headerBox(s, L, y0, 1.7, 0.38, "2027", NAVY, 11);
  for (let m = 0; m < 12; m++) headerBox(s, gx + m * mw, y0, mw, 0.38, (m + 1) + "월", NAVY, 9.5);
  const rowsG = [
    ["① 장안옥", RED, [[1, 3, "기획, 점포 계약, 공사", "1F3864"], [4, 4, "오픈", "C00000"], [5, 10, "운영, 중간(7월)·확정(10월) 판정", "8EA9DB"], [11, 12, "표준화, 백화점", "BFBFBF"]]],
    ["② 자체 양식", RED, [[1, 5, "기획, 메뉴 개발, 점포 계약, 공사", "1F3864"], [6, 7, "오픈", "C00000"], [8, 12, "운영, 중간 판정", "8EA9DB"]]],
    ["④ 마르쉐 키친", NAVY, [[1, 6, "메뉴, 쇼케이스 기획 (선개발)", "1F3864"], [7, 12, "백화점 요청 시 1호점 오픈", "BFBFBF"]]],
    ["③ 오므토토마토", NAVY, [[7, 12, "리뉴얼 기획, 시제품 (2028 오픈)", "1F3864"]]],
    ["⑤ 베트남", MID, [[3, 6, "후보 브랜드 선정", "1F3864"], [7, 12, "협의, 계약 (2028 컨세션 오픈)", "BFBFBF"]]],
  ];
  rowsG.forEach((r, i) => {
    const y = y0 + 0.46 + i * rh;
    bigText(s, L, y, 1.7, rh - 0.1, r[0], 11.5, r[1]);
    s.addShape(pres.shapes.LINE, { x: L, y: y + rh - 0.05, w: CW, h: 0, line: { color: "D9D9D9", width: 0.5 } });
    r[2].forEach(b => {
      const x = gx + (b[0] - 1) * mw, w = (b[1] - b[0] + 1) * mw - 0.03;
      s.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.06, w, h: rh - 0.2, fill: { color: b[3] }, line: { color: b[3] } });
      bigText(s, x, y + 0.06, w, rh - 0.2, b[2], 9, ["BFBFBF", "8EA9DB"].includes(b[3]) ? BLACK : WHITE);
    });
  });
  const yb = y0 + 0.46 + 5 * rh + 0.1;
  const tw = (CW - 0.3) / 3;
  [["본사 인력", "메뉴 개발자 2명 (1월), 운영팀장·주방관리 (1~2월), 바이럴 1명 (2월)"], ["2027년 말 상태", "판정 끝난 신규 브랜드 2개, 선개발 1개, 2028 오픈 준비 2개"], ["2028년 스케일업", "백화점 입점, 컨세션 확장, 리뉴얼과 가맹 운영 매장 오픈"]].forEach((t, i) => {
    const x = L + i * (tw + 0.15);
    headerBox(s, x, yb, tw, 0.34, t[0], i === 2 ? RED : "7F7F7F", 10.5);
    textBox(s, x, yb + 0.34, tw, 0.66, [{ t: t[1], s: 10 }], { border: "BFBFBF", valign: "middle", margin: [3, 6, 3, 6] });
  });
  banner(s, "2027 신규 2개 런칭과 판정, 2028 스케일업");
}

// ---------- D11. 논의, 결정 요청 ----------
{
  const s = newSlide("7. 논의, 결정 요청", "안건은 이 자료의 논의 포인트를 모은 것. 투자 10억은 파일럿샵 5억 × 2곳(계산), 사용자 투자 목표(2026-12-17) 기준. 본사 인력 5명은 사용자 확정(2026-12-07): 메뉴 개발자 2명, 운영팀장, 주방관리, 바이럴. 리뉴얼과 가맹 운영의 주관 조직은 미정이라 논의 안건으로 둠.");
  headline(s, "5개 방향의 착수 범위가 정해져야 채용과 점포 계약을 시작할 수 있으므로, 이번 논의에서 2027년 착수 범위와 본사 인력 채용을 정하고 나머지는 1월에 확정해야 함");
  table(s, [
    ["번호", "안건", "내용", "결정 시점"],
    ["1", "2027년 착수 범위", "1안: 자체 브랜드 2개(장안옥, 양식) 신규 런칭. 나머지 3개는 기획과 협의", { t: "이번 논의", c: RED }],
    ["2", "본사 인력 5명 채용", "메뉴 개발자 2명(1월), 운영팀장·주방관리(1~2월), 바이럴 1명(2월)", { t: "이번 논의", c: RED }],
    ["3", "신규 2개 투자", "파일럿샵 5억 × 2곳 = 10억 (보증금 3억은 회수 자산), 손실 상한", "1월"],
    ["4", "리뉴얼 2건의 주관과 대상 점포", "오므토토마토, 카페아모제: 기획은 퓨처랩, 운영 주관 협의", "1월"],
    ["5", "베트남 프랜차이즈 후보", "후보 브랜드 1~2곳과 첫 매장을 둘 컨세션 사업장", "상반기"],
    ["6", "장안옥 1호점 점포", "안국·북촌·성수 점포 계약 (경영기획실 투자 심의)", "2월"],
  ], L, 1.85, CW, [0.75, 2.6, 4.9, 1.48], { fontSize: 11, rowH: 0.6 });
  banner(s, "이번 논의: 2027년 착수 범위, 본사 인력 5명 채용");
}
(async () => {
  await pres.writeFile({ fileName: OUT });
  if (THEME_JS) {
    const { applyTheme } = require(THEME_JS);
    await applyTheme(OUT, THEME);
  }
  console.log("written", OUT);
})();
