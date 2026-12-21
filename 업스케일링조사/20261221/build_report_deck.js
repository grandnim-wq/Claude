// 업스케일 브랜드 라이프사이클 최종 보고서 PPT 생성
// 사용: NODE_PATH=<pptxgenjs node_modules> node build_report_deck.js <rows.json> <out.pptx>
// rows.json : build_list.py 의 R 을 JSON으로 내보낸 것 (59개 브랜드)
// 양식 : F&B 프랜차이즈 사업전개 전략안 (좌상단 번호 제목 + 가로선, 두 줄 헤드라인, 밑줄 소제목,
//        남색 헤더 박스, 빨간 강조, 하단 남색 배너, 쪽 번호, 맑은 고딕 굵게)
const fs = require('fs');
const pptxgen = require('pptxgenjs');

const [, , ROWS, OUT] = process.argv;
const R = JSON.parse(fs.readFileSync(ROWS, 'utf-8'));

const F = '맑은 고딕';
const NAVY = '1F3864', BANNER = '002060', RED = 'C00000', BLUE = '0B5CAB', GRAY = '595959', LINE = 'BFBFBF';
const STAGE_FILL = { 도입기: 'DDEBF7', 성장기: 'E2EFDA', 성숙기: 'FFF2CC', 쇠퇴기: 'FCE4D6' };
const W = 10.83, X0 = 0.4, CW = W - 0.8;

const pres = new pptxgen();
pres.defineLayout({ name: 'STRATEGY', width: W, height: 7.5 });
pres.layout = 'STRATEGY';
pres.title = '최근 3년 F&B 업스케일 브랜드 현황과 라이프사이클';
pres.theme = { headFontFace: F, bodyFontFace: F };

let page = 0;
const base = (o = {}) => Object.assign({ fontFace: F, bold: true, color: '000000', isTextBox: true, margin: 0.04 }, o);

function newSlide(no, title) {
  const s = pres.addSlide();
  page += 1;
  s.addText(`${no}. ${title}`, base({ x: X0, y: 0.22, w: CW, h: 0.5, fontSize: 24, color: NAVY, objectName: 'index', margin: 0 }));
  s.addShape(pres.shapes.LINE, { x: X0, y: 0.8, w: CW, h: 0, line: { color: NAVY, width: 1.5 } });
  s.addText(String(page), base({ x: W / 2 - 0.4, y: 7.05, w: 0.8, h: 0.3, fontSize: 10, color: GRAY, align: 'center' }));
  return s;
}
function headline(s, text) {
  s.addText(text, base({ x: X0, y: 0.9, w: CW, h: 0.72, fontSize: 14, objectName: 'headline', valign: 'middle' }));
}
function subhead(s, text, x = X0, y = 1.72, w = CW) {
  s.addText(text, base({ x, y, w, h: 0.34, fontSize: 13, underline: { style: 'sng' }, align: 'center', color: NAVY }));
}
function banner(s, text) {
  s.addShape(pres.shapes.RECTANGLE, { x: X0, y: 6.5, w: CW, h: 0.45, fill: { color: BANNER }, line: { color: BANNER } });
  s.addText(text, base({ x: X0, y: 6.5, w: CW, h: 0.45, fontSize: 14, color: 'FFFFFF', align: 'center', valign: 'middle' }));
}
// runs : [[text, {color, size}], ...] 또는 문자열 배열 → 번호 자동
function lines(items, { size = 11, numbered = true, style = '1)', gap = 4 } = {}) {
  const out = [];
  items.forEach((it, i) => {
    const arr = Array.isArray(it) ? it : [[it]];
    const pre = numbered ? (style === '1)' ? `${i + 1}) ` : `${i + 1}. `) : '';
    arr.forEach((r, j) => {
      const o = Object.assign({ fontFace: F, bold: true, fontSize: size, color: '000000' }, r[1] || {});
      if (j === arr.length - 1 && i < items.length - 1) o.breakLine = true;
      if (j === 0) { o.paraSpaceAfter = gap; }
      out.push({ text: (j === 0 ? pre : '') + r[0], options: o });
    });
  });
  return out;
}
function headerBox(s, x, y, w, h, title, body, { size = 11, align = 'left', hh = 0.4, numbered = true, gap = 4 } = {}) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: hh, fill: { color: NAVY }, line: { color: NAVY } });
  s.addText(title, base({ x, y, w, h: hh, fontSize: 12.5, color: 'FFFFFF', align: 'center', valign: 'middle' }));
  s.addShape(pres.shapes.RECTANGLE, { x, y: y + hh, w, h: h - hh, fill: { color: 'FFFFFF' }, line: { color: NAVY, width: 1 } });
  s.addText(lines(body, { size, numbered, gap }), base({ x: x + 0.12, y: y + hh + 0.06, w: w - 0.24, h: h - hh - 0.12, valign: 'top', align }));
}
function table(s, rows, { x = X0, y = 2.1, w = CW, colW, size = 10, rowH = 0.3, alignCols = {}, fills = {} } = {}) {
  const data = rows.map((r, ri) => r.map((c, ci) => {
    const head = ri === 0;
    const cell = typeof c === 'object' && c !== null && !Array.isArray(c) ? c : { text: String(c) };
    return {
      text: cell.text,
      options: Object.assign({
        fontFace: F, bold: true, fontSize: size, valign: 'middle',
        color: head ? 'FFFFFF' : '000000',
        fill: { color: head ? NAVY : (fills[`${ri},${ci}`] || 'FFFFFF') },
        align: head ? 'center' : (alignCols[ci] || 'center'),
        margin: [0.03, 0.05, 0.03, 0.05],
      }, cell.options || {}),
    };
  }));
  s.addTable(data, { x, y, w, colW, rowH, border: { type: 'solid', color: LINE, pt: 0.75 }, autoPage: false });
}
const stageOf = (t) => ['도입기', '성장기', '성숙기', '쇠퇴기'].find((st) => t.startsWith(st));

// ── 0. 표지
{
  const s = pres.addSlide();
  page += 1;
  s.background = { color: 'FFFFFF' };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 2.35, w: W, h: 2.3, fill: { color: BANNER }, line: { color: BANNER } });
  s.addText('최근 3년 F&B 업스케일 브랜드 현황과 라이프사이클', base({ x: 0.6, y: 2.55, w: W - 1.2, h: 0.8, fontSize: 30, color: 'FFFFFF', align: 'center' }));
  s.addText('도입기 → 성장기 → 성숙기 → 쇠퇴기 판정과 시사점 (브랜드 59개)', base({ x: 0.6, y: 3.4, w: W - 1.2, h: 0.5, fontSize: 16, color: 'FFFFFF', align: 'center' }));
  s.addText('2026. 12', base({ x: 0.6, y: 5.3, w: W - 1.2, h: 0.4, fontSize: 14, color: NAVY, align: 'center' }));
}

// ── 1. 조사 개요
{
  const s = newSlide(1, '조사 개요');
  headline(s, '최근 3년 대중 외식 아이템을 업스케일한 국내 브랜드 59개를 5개 카테고리로 나눠 조사하고, 브랜드마다 라이프사이클 단계를 판정함');
  subhead(s, '조사 범위와 업스케일 레버 정의');
  headerBox(s, X0, 2.2, 4.85, 4.1, '조사 범위', [
    '목적 : 업스케일 성공 레퍼런스와 흥망성쇠 근거 확보',
    '대상 : 국내 브랜드 59개 (사례 40, 반례 11, 아이템 사이클 3, 참고·비교군 5)',
    '카테고리 : 한식 식사, 고기·구이, 돈카츠·양식·기타, 베이커리, 디저트·음료',
    '기간 : 2023~2026년 런칭 또는 확장·축소가 일어난 브랜드',
    '방법 : 카테고리별 조사 7건 병렬 수행, 언론 보도·공식 자료·캐치테이블 결산 기준',
  ], { size: 12, gap: 12 });
  headerBox(s, X0 + 5.18, 2.2, 4.85, 4.1, '업스케일 레버 5개', [
    [['① 원물 스펙 : ', { color: BLUE }], ['산지, 품종, 숙성 (흑돼지, 와규, 임실 치즈)']],
    [['② 장비·먹는 방식 : ', { color: BLUE }], ['짚불, 돌주물판, 1인 인덕션, 테이블 전골']],
    [['③ 시간 서사 : ', { color: BLUE }], ['노포, 한옥, 적산가옥, 추억 메뉴 리바이벌']],
    [['④ 공간 : ', { color: BLUE }], ['테마 인테리어, 중정, 오픈키친 공연']],
    [['⑤ 포장·커스텀 : ', { color: BLUE }], ['선물 포장, 토핑 커스텀, 블랙 박스']],
  ], { size: 12, numbered: false, gap: 16 });
  banner(s, '카테고리 5개, 브랜드 59개, 근거 등급 4단계로 정리');
  s.addNotes('근거 등급 : 원문확인(기사·공식 페이지 직접 열람), 공시-집계(기존 조사에서 확보한 집계 값), 검색요약, 추론. 상세 카드와 출처 URL은 업스케일링조사/20261221/조사/01~07 파일.');
}

// ── 2. 판정 기준
{
  const s = newSlide(2, '라이프사이클 판정 기준');
  headline(s, '라이프사이클은 매장 수, 실적, 수요 신호, 본부 행동 4개 지표로 판정하고, 2개 이상 맞으면 확정, 1개면 잠정으로 구분함');
  subhead(s, '단계별 판정 지표');
  const st = ['도입기', '성장기', '성숙기', '쇠퇴기'];
  st.forEach((t, i) => {
    s.addShape(pres.shapes.CHEVRON, { x: X0 + i * 2.53, y: 2.18, w: 2.45, h: 0.5, fill: { color: i === 3 ? RED : NAVY }, line: { color: 'FFFFFF' } });
    s.addText(t, base({ x: X0 + i * 2.53, y: 2.18, w: 2.45, h: 0.5, fontSize: 13, color: 'FFFFFF', align: 'center', valign: 'middle' }));
  });
  const rows = [
    ['지표', '도입기', '성장기', '성숙기', '쇠퇴기'],
    ['매장 수', '1~3개, 출점 구조 미정', '연 30% 또는 10개 이상 순증', '순증 ±10% 정체, 직영 소수 유지', '2년 연속 감소, 정점 대비 -20%'],
    ['실적·자본', '미공개가 보통', '매출 두 자릿수 증가, 투자 유치', '이익률 하락, 매각(엑시트)', '적자 전환, 계속기업 불확실성'],
    ['수요 신호', '오픈런, 웨이팅', '신규점도 대기, 순위 상위', '본점만 대기', '대기 소멸'],
    ['본부 행동', '직영 운영, 메뉴 다듬기', '가맹 개시, 백화점 입점, 해외 1호점', '라인 확장, 협업, 해외', '가맹 철회, 법인 축소, 매각 타진'],
  ];
  const fills = {};
  for (let r = 1; r <= 4; r++) for (let c = 1; c <= 4; c++) fills[`${r},${c}`] = STAGE_FILL[st[c - 1]];
  table(s, rows, { y: 2.85, colW: [1.43, 2.15, 2.15, 2.15, 2.15], size: 10.5, rowH: 0.62, fills });
  s.addText('직영 소수 유지형(명동교자, 숙성도, 정돈 등)은 매장 수 대신 점당 매출과 대기로 판정하고 <성숙기(직영 유지형)>으로 표기함',
    base({ x: X0, y: 6.05, w: CW, h: 0.35, fontSize: 10.5, color: BLUE, align: 'center' }));
  banner(s, '정점 시점과 다음 단계 신호를 브랜드마다 함께 기록');
}

// ── 3. 결과 요약
{
  const s = newSlide(3, '조사 결과 요약');
  headline(s, '업스케일로 줄을 세운 경험은 직영 15곳 안쪽에서만 유지되었으므로, 시그니처 검증 뒤 출점 속도 상한을 정하고 확장해야 함');
  subhead(s, '흥망성쇠에서 나온 결론 5개');
  const items = [
    ['줄 세운 경험은 직영 15곳 안쪽에서 유지', '명동교자 직영 4곳 매출 352억, 숙성도 10곳 점당 연매출 43.5억, 런던베이글뮤지엄 8개 수준 매출 938억(2025)'],
    ['연 40개 이상 출점 → 정점 다음 해 해지 > 신규', '삼산회관 131 → 64개, 고반식당 118 → 65개, 연돈볼카츠 68 → 33곳, 노티드 45 → 28곳'],
    ['50개 넘게 버틴 업스케일은 매장 단위 복제 레버 보유', '석암 4 → 80개 돌파(돌주물판), 옥된장 17 → 98개(테이블 전골), 60계치킨 매출 314억 → 1,586억(조리 규칙)'],
    ['단일 아이템 유행은 과열기가 짧아지는 중', '탕후루 약 11개월, 약과 6~12개월, 두쫀쿠 약 4개월. 편의점 PB 출시가 정점 신호'],
    ['매각은 성장기 끝 또는 2차 성장의 출발점', '런던베이글뮤지엄 인수 해 매출 증가율 120.9% → 17.8%, 밀도는 매일유업 계열 인수 뒤 10 → 14호점 이상'],
  ];
  items.forEach(([k, v], i) => {
    const y = 2.18 + i * 0.84;
    s.addShape(pres.shapes.OVAL, { x: X0 + 0.05, y: y + 0.1, w: 0.5, h: 0.5, fill: { color: i === 1 ? RED : NAVY }, line: { color: 'FFFFFF' } });
    s.addText(String(i + 1), base({ x: X0 + 0.05, y: y + 0.1, w: 0.5, h: 0.5, fontSize: 14, color: 'FFFFFF', align: 'center', valign: 'middle' }));
    s.addShape(pres.shapes.RECTANGLE, { x: X0 + 0.7, y, w: CW - 0.7, h: 0.72, fill: { color: 'FFFFFF' }, line: { color: NAVY, width: 1 } });
    s.addText([
      { text: k, options: { fontFace: F, bold: true, fontSize: 12, color: i === 1 ? RED : NAVY, breakLine: true } },
      { text: v, options: { fontFace: F, bold: true, fontSize: 10.5, color: '000000' } },
    ], base({ x: X0 + 0.82, y: y + 0.04, w: CW - 0.95, h: 0.64, valign: 'middle' }));
  });
  banner(s, '출점 속도 상한과 복제 가능한 시그니처가 수명을 결정');
}

// ── 4. 단계별 분포
{
  const s = newSlide(4, '라이프사이클 단계별 분포');
  headline(s, '59개 중 성장기는 11개이고 2023년 이후 런칭 브랜드는 4개뿐이며, 성숙기 27개 중 13개는 직영 소수로 매장을 묶은 브랜드임');
  const st = ['도입기', '성장기', '성숙기', '쇠퇴기'];
  st.forEach((t, i) => {
    const n = R.filter((x) => stageOf(x[10]) === t).length;
    const x = X0 + 1.43 + i * 2.15;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.72, w: 2.05, h: 0.62, fill: { color: STAGE_FILL[t] }, line: { color: i === 3 ? RED : NAVY, width: 1 } });
    s.addText([
      { text: `${t}  `, options: { fontFace: F, bold: true, fontSize: 12, color: NAVY } },
      { text: `${n}개`, options: { fontFace: F, bold: true, fontSize: 22, color: i === 3 ? RED : NAVY } },
    ], base({ x, y: 1.72, w: 2.05, h: 0.62, align: 'center', valign: 'middle' }));
  });
  const cats = [...new Set(R.map((x) => x[0]))];
  const rows = [['카테고리', ...st]];
  const fills = {};
  cats.forEach((c, ri) => {
    rows.push([c, ...st.map((t, ci) => {
      fills[`${ri + 1},${ci + 1}`] = STAGE_FILL[t];
      return R.filter((x) => x[0] === c && stageOf(x[10]) === t).map((x) => x[1].replace(/\(.*\)/, '') + (x[2].includes('추가 발굴') ? '*' : '')).join(', ');
    })]);
  });
  table(s, rows, { y: 2.45, colW: [1.43, 2.15, 2.15, 2.15, 2.15], size: 9.5, rowH: [0.3, 0.6, 0.6, 0.72, 0.72, 0.62], fills });
  s.addText('* 추가 발굴 18개. 직영 유지형, 해외형, 잠정 판정 구분은 부록 브랜드 리스트 참고',
    base({ x: X0, y: 6.15, w: CW, h: 0.28, fontSize: 9.5, color: GRAY, align: 'center' }));
  banner(s, '업스케일 브랜드의 성숙기는 정체보다 일부러 멈춤에 가까움');
}

// ── 5. 성장기
{
  const s = newSlide(5, '성장기 브랜드 11개');
  headline(s, '성장기 11개 중 다점포로 크는 곳은 장비·조리 규칙(석암, 옥된장, 60계치킨)과 원물·자체 공장(벤슨)을 가진 브랜드임');
  const rows = [
    ['브랜드', '원래 아이템 + 업스케일 레버', '출점 방식', '매장 수·실적', '판정'],
    ['석암생소금구이', '생삼겹 + ② 돌주물판 ③ 레트로', '가맹', '4개(2024) → 56개(2025) → 80개 돌파(2026-06)', '확정'],
    ['옥된장', '된장찌개 + ② 테이블 전골 ⑤ 재료 선택', '가맹', '17개 → 81개 → 98개(2023~2025)', '확정'],
    ['60계치킨', '치킨 + ① 60마리마다 새 기름', '가맹', '매출 314억(2020) → 1,586억(2025)', '잠정'],
    ['벤슨', '아이스크림 + ① 국산 원유·자체 공장', '직영', '1호점(2025-05) → 26호점(2026-10)', '확정'],
    ['한정선', '찹쌀떡 + ① 생과일 ③ 한옥풍 ⑤ 선물 포장', '직영(백화점)', '1개 → 7개, 매출 234억·영업이익 71억', '확정'],
    ['밀도', '식빵 + ① 단일 품목 당일 생산', '직영(백화점)', '10개(2024-05) → 14호점 이상(2025-03)', '확정'],
    ['이재모피자', '피자 + ① 임실 치즈 직거래', '직영', '매출 167억(2023) → 461억(2025)', '확정'],
    ['청와옥', '순대국 + ④ 한식당 인테리어 ② 편백정식', '직영', '직영 7곳(시점 불명)', '잠정'],
    ['옥동식', '돼지곰탕 + ① 맑은 국물 단일 메뉴', '직영·해외', '뉴욕 2곳, 파리 1곳(2025-12)', '잠정'],
    ['굿솔', '쌀국수 + ④ 용리단길 공간', '확인 못함', '1년에 9호점 돌파(2023-01)', '잠정'],
    ['뚜쥬루', '지역 베이커리(레버 확인 못함)', '확인 못함', '매출 253억(2024, +126%)', '잠정'],
  ];
  const fills = {};
  [1, 2, 3, 4].forEach((r) => { fills[`${r},0`] = STAGE_FILL['성장기']; });
  table(s, rows, { y: 1.75, colW: [1.55, 3.2, 1.2, 3.33, 0.75], size: 10, rowH: 0.36, alignCols: { 1: 'left', 3: 'left' }, fills });
  banner(s, '석암, 옥된장의 2026년 폐점 보도가 다음 확인 지점');
  s.addNotes('출처 : 조사/01(옥된장, 청와옥, 옥동식), 02(석암), 03(이재모피자), 05(한정선), 06(60계치킨, 굿솔), 07(벤슨, 밀도, 뚜쥬루). 60계치킨 매장 수는 618개(2021-10) 이후 확인 못함.');
}

// ── 6. 성숙기
{
  const s = newSlide(6, '성숙기 브랜드 27개');
  headline(s, '성숙기 27개는 직영 소수 유지형과 확장 정체형으로 나뉘며, 확장 정체형은 다점포 확장 2~4년 차에 출점이 멈추는 구조임');
  subhead(s, '유형별 대표 브랜드와 숫자');
  headerBox(s, X0, 2.2, 4.85, 4.15, '직영 소수 유지형 13개 : 점당 매출을 지킴', [
    '명동교자 : 직영 4곳, 매출 352억·영업이익 127억',
    '숙성도 : 10곳 유지, 점당 연매출 43.5억',
    '런던베이글뮤지엄 : 8개 수준, 매출 938억',
    '몽탄 3곳, 금돼지식당 1곳 + 타이베이',
    '육전식당 5개, 광화문국밥 1개, 코끼리베이글 3개',
    '정돈 직영 15곳 : 매출 208억, 영업이익률 1.1%',
    '온천집 4~5곳, 테디뵈르하우스 2개, 산청숯불가든, 봉피양',
  ], { size: 11.5, gap: 11 });
  headerBox(s, X0 + 5.18, 2.2, 4.85, 4.15, '확장 정체형 14개 : 출점이 멈춤', [
    '솔솥 : 67개 → 65개, 연 17~19개 출점',
    '요아정 : 680개 돌파 → 660여 개',
    '푸라닭 : 729곳 → 715곳',
    '노랑통닭 : 748개, 점당 매출 -5.5%, 폐점 11 → 65개',
    '청기와타운 31 → 29개, 뭉텅 34 → 34개',
    '다운타우너 : 17곳, 영업이익 6.5억 → 손실 16.3억',
    '청년다방, 아우어베이커리, 폴 바셋, 요거트월드, 파이브가이즈, 테라로사, 포비',
  ], { size: 11.5, gap: 11 });
  banner(s, '점당 매출 유지를 위한 매장 수 상한 설정');
}

// ── 7. 쇠퇴기
{
  const s = newSlide(7, '쇠퇴기 브랜드 14개');
  headline(s, '쇠퇴기 14개는 급출점 뒤 해지, 단일 레버·이름값, 아이템 유행 3가지 유형으로 나뉘며 모두 정점 2년 안에 꺾임');
  const rows = [
    ['유형', '브랜드', '정점 → 최근', '꺾인 지점'],
    [{ text: '급출점 뒤 해지', options: { color: RED } }, '삼산회관', '131개(2023) → 64개(2025)', '연 67~68개 출점 뒤 해지 48, 55건'],
    ['', '고반식당', '118개(2023) → 65개(2025)', '신규 39개 → 다음 해 해지 35건'],
    ['', '수백당(잠정)', '77개(2023) → 67개(2024)', '연 48개 출점 뒤 해지·종료 > 신규'],
    ['', '노티드', '45곳(2024) → 28곳(2026-10)', '출점 확대로 희소성 상실, 영업손실 85.5억'],
    [{ text: '단일 레버·이름값', options: { color: RED } }, '바르다김선생', '144개(2022) → 94개(2025)', '재료만 올림, 점당 매출 유지에도 -35%'],
    ['', '에그드랍', '152개(2023) → 77개(2025)', '원물 레버, 계란 원가 충격'],
    ['', '타타스베이글', '38개(2023) → 21개(2025)', '공간 레버를 소형 유닛으로 복제'],
    ['', '연돈볼카츠', '68곳(2022) → 33곳(2024)', '원조 이름만 옮김'],
    ['', '니커버커베이글', '2개(2023) → 0개(2025-10)', '붐 후반 2~3위권 철수'],
    [{ text: '아이템 유행', options: { color: RED } }, '탕후루, 두쫀쿠, 약과', '확산 → 정점 4~12개월', '편의점 PB 출시 뒤 하락'],
    ['', '흑화당, 스시 오마카세', '21 → 6개 / 검색지수 100 → 15', '원물 하나, 기념일 가격대'],
  ];
  table(s, rows, { y: 1.75, colW: [1.55, 2.0, 2.9, 3.58], size: 10, rowH: 0.37, alignCols: { 3: 'left' } });
  banner(s, '정점 다음 해 해지 급증이 쇠퇴기 진입의 공통 신호');
}

// ── 8. 패턴 1 출점 속도
{
  const s = newSlide(8, '패턴 1 : 출점 속도와 해지');
  headline(s, '연 40개 넘게 출점한 브랜드는 정점 다음 해 해지가 신규를 넘었고, 연 20개 안쪽으로 출점한 솔솥은 -3% 정체 수준임');
  subhead(s, '정점 매장 수와 최근 매장 수 비교 (단위 : 개)');
  const labels = ['삼산회관', '고반식당', '수백당', '연돈볼카츠', '노티드', '솔솥(대조)'];
  s.addChart(pres.charts.BAR, [
    { name: '정점', labels, values: [131, 118, 77, 68, 45, 67] },
    { name: '최근', labels, values: [64, 65, 67, 33, 28, 65] },
  ], {
    x: X0, y: 2.15, w: 6.1, h: 4.2, barDir: 'col', barGrouping: 'clustered',
    chartColors: [NAVY, RED], showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 10, dataLabelFontFace: F, dataLabelFontBold: true,
    catAxisLabelFontFace: F, catAxisLabelFontSize: 10, catAxisLabelFontBold: true, valAxisHidden: true,
    valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, showLegend: true, legendPos: 't', legendFontFace: F, legendFontSize: 10,
  });
  headerBox(s, X0 + 6.3, 2.15, 3.73, 4.2, '정점 해 출점 → 다음 해', [
    '삼산회관 : 신규 68, 67개 → 해지 48, 55건',
    '고반식당 : 신규 39개 → 해지 35, 32건',
    '수백당 : 신규 48개 → 해지·종료 24 > 신규 14',
    '연돈볼카츠 : 4 → 68곳 → 해지 23, 18건',
    [['솔솥 : 신규 17, 19개 → 67 → 65개', { color: BLUE }]],
    [['같은 구간 : 석암 신규 52(해지 0), 옥된장 신규 64', { color: RED }]],
  ], { size: 10 });
  banner(s, '출점 속도가 그대로 해지 속도로 돌아옴');
  s.addNotes('정점과 최근 연도 : 삼산회관 2023→2025, 고반식당 2023→2025, 수백당 2023→2024, 연돈볼카츠 2022→2024, 노티드 2024→2026-10, 솔솥 2024→2025. 매장 수와 신규·해지 건수는 기존 조사에서 확보한 집계 값(공시-집계)과 보도 기준. 정보공개서 추가 분석은 하지 않음.');
}

// ── 9. 패턴 2 점당 매출
{
  const s = newSlide(9, '패턴 2 : 매장 수와 점당 매출');
  headline(s, '같은 고기 구이 안에서도 매장 10개 점당 43.5억 → 56개 17.3억 → 151개 6.3억으로, 매장이 늘수록 점당 매출이 낮아지는 구조임');
  subhead(s, '가맹점 평균 연매출 (단위 : 억 원, 괄호는 매장 수)');
  const labels = ['숙성도(10)', '청기와타운(29)', '석암(56)', '솔솥(65)', '하남돼지집(151)', '고반식당(65)', '옥된장(98)', '삼산회관(64)', '타타스베이글(21)'];
  s.addChart(pres.charts.BAR, [{ name: '점당 연매출', labels, values: [43.5, 18.6, 17.3, 6.7, 6.3, 5.5, 5.2, 2.4, 1.5] }], {
    x: X0, y: 2.15, w: 6.6, h: 4.2, barDir: 'bar', chartColors: [NAVY], dataLabelFormatCode: '0.0',
    showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 10, dataLabelFontFace: F, dataLabelFontBold: true,
    catAxisLabelFontFace: F, catAxisLabelFontSize: 10, catAxisLabelFontBold: true, catAxisOrientation: 'maxMin',
    valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, showLegend: false,
  });
  headerBox(s, X0 + 6.8, 2.15, 3.23, 4.2, '직영 유지형 이익률', [
    '명동교자 36.1%',
    '이재모피자 27.6%',
    '런던베이글뮤지엄 27.2%',
    [['정돈 1.1% (직영 15곳)', { color: RED }]],
    [['매장 면적과 업종이 달라 단순 비교 불가. 숙성도는 점당 약 173평 관광지 매장', { color: GRAY, size: 9.5 }]],
  ], { size: 11 });
  banner(s, '다점포 확장은 점당 매출 하락을 감수하는 선택');
  s.addNotes('점당 매출 연도 : 하남돼지집 2024, 나머지 2025. 이익률 일부는 계산값(추론).');
}

// ── 10. 패턴 3 레버
{
  const s = newSlide(10, '패턴 3 : 레버별 매장 수 상한');
  headline(s, '매장 단위로 옮길 수 있는 장비·조리 규칙, 커스텀·포장 레버만 수백 개까지 복제됐고, 건물·공간 레버는 직영 1~8곳에 머물렀음');
  const rows = [
    ['레버', '버틴 매장 수', '사례', '꺾인 사례'],
    ['② 장비·먹는 방식·조리 규칙', '다점포 50~600개', '석암 80개 돌파, 옥된장 98개, 60계치킨 618개(2021)', '아직 없음'],
    ['⑤ 커스텀·포장', '수백 개', '요아정 680개, 푸라닭 715곳, 청년다방 356개', '에그드랍 152 → 77개'],
    ['① 원물 스펙', '식사 직영 1~15곳', '숙성도 10곳, 육전식당 5개, 벤슨 26호점', '바르다김선생 144 → 94개, 흑화당 21 → 6개'],
    ['③ 시간 서사', '건물형 1~3곳', '무구옥 2곳, 몽탄 3곳, 명동교자 4곳', '삼산회관 131 → 64개'],
    ['④ 공간', '직영 2~8곳', '런던베이글뮤지엄 8개, 온천집 4~5곳', '노티드 45 → 28곳, 타타스베이글 38 → 21개'],
    ['레버 없음(이름, 유행)', '1~2년', '', '연돈볼카츠 68 → 33곳, 탕후루, 두쫀쿠'],
  ];
  const fills = { '1,0': 'E2EFDA', '2,0': 'E2EFDA' };
  table(s, rows, { y: 1.75, colW: [2.1, 1.5, 3.4, 3.03], size: 10, rowH: 0.52, alignCols: { 2: 'left', 3: 'left' }, fills });
  s.addText([
    { text: '오래 버틴 브랜드는 레버 2~3개를 묶었음(몽탄 ①②③④, 한정선 ①③⑤, 석암 ②③). ', options: { color: NAVY } },
    { text: '예외는 60계치킨 60마리, 육전식당 2.5cm처럼 조리 규칙을 숫자로 말한 경우임', options: { color: RED } },
  ], base({ x: X0, y: 5.6, w: CW, h: 0.6, fontSize: 11, align: 'center', valign: 'middle' }));
  banner(s, '다점포 복제는 매장 단위로 옮겨지는 레버에서만 가능');
}

// ── 11. 패턴 4 아이템 주기
{
  const s = newSlide(11, '패턴 4 : 아이템 유행 주기');
  headline(s, '단일 아이템 유행의 과열기는 탕후루 약 11개월, 두쫀쿠 약 4개월로 짧아지는 중이며, 편의점 PB 출시가 정점 신호로 조사됨');
  const rows = [
    ['아이템', '확산 시작', '정점', '걸린 기간', '이후'],
    ['스시 오마카세', '2019~2023', '2023-01', '약 3~4년', '검색지수 100 → 15, 일식 음식점 폐업 2,593곳'],
    ['베이글 후발', '2022', '2023', '약 1년', '타타스베이글 38 → 21개, 니커버커베이글 철수'],
    ['탕후루', '2022-10', '2023-09~11', '약 11개월', '2024 상반기 개업 50곳, 폐업 190곳'],
    ['약과', '2022 하반기', '2023 상반기', '6~12개월', '올리브영, 편의점 PB가 수요를 흡수'],
    ['두쫀쿠', '2025-09', '2025-12~2026-01', '약 4개월', '매장당 월 판매 1,000건 이상 → 약 800건'],
  ];
  const fills = { '5,3': 'FCE4D6', '3,3': 'FCE4D6' };
  table(s, rows, { y: 1.75, colW: [1.6, 1.4, 1.75, 1.3, 3.98], size: 10.5, rowH: 0.5, alignCols: { 4: 'left' }, fills });
  headerBox(s, X0, 5.0, CW, 1.35, '출점 판단', [
    '트렌드 아이템으로 매장을 새로 열면 원재료 고점에서 재고를 떠안음(카다이프 5kg 6만원 → 14만원)',
    '붐 후반에는 1등 브랜드로 수요가 쏠리고 2~3위권이 먼저 빠짐(런던베이글뮤지엄 vs 타타스, 니커버커)',
  ], { size: 10.5 });
  banner(s, '트렌드 아이템 단독 출점은 원재료 고점 재고 위험');
  s.addNotes('기간 계산은 추론. 탕후루·두쫀쿠 판매 데이터는 원문확인 기사, 약과는 검색요약 포함.');
}

// ── 12. 패턴 5, 6
{
  const s = newSlide(12, '패턴 5, 6 : 수명 연장과 매각');
  headline(s, '성숙기 수명은 해외 출점, 협업 상품, 계열 브랜드, 포맷 이동으로 늘렸고, 매각은 성장기 끝에 나오거나 인수자 채널로 2차 성장의 출발점이 됨');
  headerBox(s, X0, 1.75, 4.85, 4.6, '수명 연장 장치 4가지', [
    [['해외 출점 : ', { color: BLUE }], ['금돼지식당 타이베이, 옥동식 뉴욕·파리, 온천집 뉴욕, 석암 쿠알라룸푸르, 요아정 중국']],
    [['협업 상품 : ', { color: BLUE }], ['한정선 GS25 찹쌀떡 한 달여 60만 개, 아우어베이커리 노브랜드 5종']],
    [['계열 브랜드 : ', { color: BLUE }], ['런던베이글뮤지엄 → 아티스트베이커리, 산청숯불가든 → 석암 → 달맞이광장바베큐']],
    [['포맷 이동 : ', { color: BLUE }], ['요아정 배달형 → 홀 카페형, 연돈볼카츠 → 연돈튀김덮밥, 테라로사 400평 플래그십']],
  ], { size: 11.5, gap: 14 });
  headerBox(s, X0 + 5.18, 1.75, 4.85, 4.6, '매각 시점과 이후', [
    [['성장기 끝 : ', { color: RED }], ['런던베이글뮤지엄 2025 인수, 같은 해 매출 증가율 120.9% → 17.8%']],
    [['성장기 끝 : ', { color: RED }], ['요아정 2024 인수(400억), 이듬해 680개로 정점']],
    [['이익 꺾인 직후 : ', { color: RED }], ['파이브가이즈(약 523억), 요거트월드(100억 안팎), 다운타우너']],
    [['2차 성장 : ', { color: BLUE }], ['밀도, 매일유업 계열 157억 인수 뒤 백화점으로 10 → 14호점 이상']],
    [['2차 성장 : ', { color: BLUE }], ['노랑통닭, 2020 인수(700억) 뒤 519 → 748개']],
  ], { size: 11.5, gap: 12 });
  banner(s, '인수 레퍼런스는 인수 뒤 실적까지 함께 검증');
}

// ── 13. 시사점
{
  const s = newSlide(13, '시사점');
  headline(s, '지갑은 확실한 경험과 확실한 가성비에만 열리므로, 중간 가격대 브랜드는 복제 가능한 시그니처를 먼저 검증하고 라인 확장으로 수명을 늘려야 함');
  subhead(s, '사업계획서 시사점 문안');
  s.addShape(pres.shapes.RECTANGLE, { x: X0, y: 2.2, w: CW, h: 1.55, fill: { color: 'F2F2F2' }, line: { color: NAVY, width: 1.5 } });
  s.addText([
    { text: '지갑은 <확실한 경험>과 <확실한 가성비>에만 열리며, 업스케일 브랜드가 <확실한 경험>을 지킨 구간은 ', options: { color: '000000', breakLine: false } },
    { text: '직영 15곳 안쪽', options: { color: RED } },
    { text: '이었음. 중간 가격대 브랜드는 매장에서 복제되는 시그니처를 먼저 검증하고, 출점 속도를 ', options: { color: '000000' } },
    { text: '연 20개 안쪽', options: { color: RED } },
    { text: '으로 묶은 뒤 라인 확장으로 수명을 늘려야 함', options: { color: '000000' } },
  ], base({ x: X0 + 0.2, y: 2.25, w: CW - 0.4, h: 1.45, fontSize: 14, align: 'center', valign: 'middle' }));
  const cards = [
    ['확실한 경험의 상한', '줄 세운 경험은 직영 15곳 안쪽에서 유지. 연 40개 이상 출점 브랜드는 2년 안에 해지 > 신규'],
    ['복제되는 시그니처', '다점포 100개 안팎까지 간 곳은 장비, 먹는 방식, 조리 규칙, 커스텀이 매장 단위로 옮겨짐'],
    ['재출시·라인 확장', '트렌드 아이템 과열기 4~11개월. 새 아이템보다 검증된 시그니처의 재출시와 라인 확장이 실패 비용이 낮음'],
  ];
  cards.forEach(([t, b], i) => headerBox(s, X0 + i * 3.42, 4.0, 3.19, 2.35, t, [b], { size: 10.5, numbered: false }));
  banner(s, '시그니처 고정, 출점 속도 관리, 라인 확장 순서로 설계');
  s.addNotes('원래 시사점(인수인계 문서) : 지갑은 확실한 경험(글로벌 1호점, K-디저트, 호텔급)과 확실한 가성비에만 열림. 중간 가격대 브랜드는 검증된 메뉴의 재출시나 라인 확장처럼 실패 확률이 낮은 시그니처 전략이 유효함. 라이프사이클 근거를 더해 보정함.');
}

// ── 14. 신규 브랜드 적용
{
  const s = newSlide(14, '신규 브랜드 적용 방향');
  headline(s, '신규 브랜드는 시그니처를 장비와 조리 규칙으로 설계하고, 직영 1~3개 검증 뒤 연 20개 안쪽으로 출점 속도를 묶어야 함');
  const steps = ['시그니처 설계', '직영 검증', '출점 속도 상한', '채널 확장'];
  steps.forEach((t, i) => {
    s.addShape(pres.shapes.CHEVRON, { x: X0 + i * 2.53, y: 1.75, w: 2.45, h: 0.48, fill: { color: NAVY }, line: { color: 'FFFFFF' } });
    s.addText(t, base({ x: X0 + i * 2.53, y: 1.75, w: 2.45, h: 0.48, fontSize: 12.5, color: 'FFFFFF', align: 'center', valign: 'middle' }));
  });
  headerBox(s, X0, 2.45, 3.19, 3.9, '시그니처', [
    '매장 단위로 복제되는 장비·먹는 방식으로 설계(석암 돌주물판, 옥된장 테이블 전골)',
    '조리 규칙은 숫자로 말함(60계 60마리, 육전식당 2.5cm)',
    '노포·공간 레버는 1호점 랜드마크 매장용으로 한정',
  ], { size: 10.5 });
  headerBox(s, X0 + 3.42, 2.45, 3.19, 3.9, '출점 속도', [
    '직영 1~3개에서 시그니처와 손익 검증',
    '확장은 연 20개 안쪽(솔솥 67 → 65개 정체 수준)',
    '연 40개 이상은 해지 급증 구간(삼산회관, 고반식당)',
    '석암, 옥된장 2026년 폐점 보도로 상한 재조정',
  ], { size: 10.5 });
  headerBox(s, X0 + 6.84, 2.45, 3.19, 3.9, '채널 확장', [
    '공간형 레버 : 직영 소수 + 백화점·컨세션 입점(한정선, 런던베이글뮤지엄 부산 서면점)',
    '장비형 레버 : 다점포 확장',
    '장안옥 : 한양식 김치구이 불판과 테이블 조리를 복제 단위로, 삼산회관 추이를 출점 속도 기준선으로',
  ], { size: 10.5 });
  banner(s, '직영 검증 → 출점 속도 상한 → 채널 확장 순서로 추진');
  s.addNotes('이 장은 조사 결과를 바탕으로 한 추론임.');
}

// ── 부록 : 브랜드 리스트
const PER = 10;
for (let p = 0; p < Math.ceil(R.length / PER); p++) {
  const part = R.slice(p * PER, (p + 1) * PER);
  const s = newSlide('부록', `브랜드 리스트 ${R.length}개 (${p + 1}/${Math.ceil(R.length / PER)})`);
  headline(s, `업스케일 브랜드 ${R.length}개의 원래 아이템, 업스케일 레버, 매장 수 추이, 라이프사이클 판정을 정리함`);
  const rows = [['No', '카테고리', '브랜드', '아이템 + 레버', '매장 수 추이', '단계(판정)']];
  const fills = {};
  part.forEach((x, i) => {
    const n = p * PER + i + 1;
    rows.push([String(n), x[0], x[1] + (x[2].includes('추가 발굴') ? '*' : ''), `${x[3]} + ${x[4]}`, x[8], `${x[10]}(${x[11]})`]);
    fills[`${i + 1},5`] = STAGE_FILL[stageOf(x[10])];
  });
  table(s, rows, { y: 1.68, colW: [0.4, 1.15, 1.45, 3.05, 2.85, 1.13], size: 8, rowH: 0.42, alignCols: { 3: 'left', 4: 'left' }, fills });
  banner(s, '상세 근거와 출처 URL은 조사/01~07 파일 참고');
}

// ── 부록 : 한계
{
  const s = newSlide('부록', '조사 한계와 근거 등급');
  headline(s, '숫자는 언론 보도와 기존 집계 값 기준이라 독립 검증 값이 아니며, 잠정 판정 브랜드는 다음 보도로 다시 확인해야 함');
  headerBox(s, X0, 1.75, 4.85, 4.6, '근거 등급', [
    '원문확인 : 기사·공식 페이지를 직접 열어 읽음',
    '공시-집계 : 기존 조사에서 확보한 정보공개서 집계 값(추가 조회와 분석은 하지 않음)',
    '검색요약 : 검색 결과 요약만 확인',
    '추론 : 계산, 판단(프리미엄 폭, 이익률, 기간)',
  ], { size: 11.5, gap: 12 });
  headerBox(s, X0 + 5.18, 1.75, 4.85, 4.6, '확인 필요', [
    '한정선 매출 234억의 회계연도',
    '요거트월드 매장 수(250호점과 189개 표기 엇갈림)',
    '다운타우너 매각 금액(보도마다 다름)',
    '무구옥, 몽탄, 톤쇼우, 탉의 개점 연도와 운영사',
    '청와옥, 정백선순대, 산청숯불가든의 다점포 확장 여부',
    '60계치킨 2022년 이후 매장 수',
    '누데이크, 카멜커피, 어니언, 프릳츠, 능라도, 효뜨는 보도 부족으로 제외',
  ], { size: 11.5, gap: 9 });
  banner(s, '덱에 쓰는 숫자는 발표 전 보도 원문으로 다시 대조');
}

pres.writeFile({ fileName: OUT }).then(() => console.log('written', OUT, page, 'slides'));
