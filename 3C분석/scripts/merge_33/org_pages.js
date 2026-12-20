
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
