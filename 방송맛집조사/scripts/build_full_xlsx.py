import json, re, sys, os
from collections import defaultdict, OrderedDict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

T = json.load(open(sys.argv[1], encoding='utf-8'))['tables']
OUT = sys.argv[2]

FONT = '맑은 고딕'
NAVY = '1F3864'
F_H = Font(name=FONT, bold=True, color='FFFFFF', size=10)
F_B = Font(name=FONT, bold=True, size=10)
F_N = Font(name=FONT, bold=False, size=10)
F_T = Font(name=FONT, bold=True, size=14, color=NAVY)
F_S = Font(name=FONT, bold=True, size=11, color=NAVY)
F_R = Font(name=FONT, bold=True, size=10, color='C00000')
FILL_H = PatternFill('solid', fgColor=NAVY)
FILL_K = PatternFill('solid', fgColor='DDEBF7')
FILL_Y = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
CEN = Alignment(wrap_text=True, vertical='center', horizontal='center')

def strip_md(s):
    s = re.sub(r'`', '', s or '')
    return s.strip()

def write_table(ws, r0, headers, rows, widths=None, key_cols=0, bold_cols=()):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=r0, column=j, value=h)
        c.font = F_H; c.fill = FILL_H; c.alignment = CEN; c.border = BOX
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=r0 + i, column=j, value=v)
            c.alignment = WRAP; c.border = BOX
            c.font = F_B if (j <= key_cols or j in bold_cols) else F_N
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    return r0 + len(rows) + 1

def title(ws, text, sub=None):
    ws.cell(row=1, column=1, value=text).font = F_T
    if sub:
        ws.cell(row=2, column=1, value=sub).font = F_N
    return 4

wb = Workbook()

# ---------------- 1. 요약 ----------------
ws = wb.active; ws.title = '1_요약'
r = title(ws, '방송 김치요리 노포 조사: 삼산회관 서브 브랜드 상호 원자료 통합',
          '작성 2026-12-18 / 출처: 방송맛집조사/20261218 폴더의 원자료, 공식 파일 / 근거 태그 [원문확인] [원문확인-공식] [검색요약] [추론]')
ws.cell(row=r, column=1, value='결론').font = F_S; r += 1
concl = [
    ('1', '김치찌개, 두루치기 노포 상호는 <식당>, <집>이 대부분이고 <옥>은 김치요리 노포에서 드묾(백년가게 김치요리 0곳, 방송 김치요리 매장 약 650행 중 보건옥, 명성옥, 김치옥 3곳). 서브 브랜드가 <옥>을 쓰면 겹치는 경쟁 상호 없이 노포 어감을 확보할 수 있음'),
    ('2', '삼산회관 모티브 노포 [삼산옥]은 김치찌개 집이 아니라 진안 백운면 삼거리의 정육점 겸 돼지 생고기 구이집으로 확인됨(대전일보 2006-08-07, 근 600g 단위 판매, 묵은지 쌈). 생생정보 방영 회차는 공식 사이트(2017년 이후)와 검색 모두에서 확인 못함'),
    ('3', '여러 방송에 반복 등장한 김치요리 노포는 진로집(대전), 은주정(방산시장), 굴다리식당(공덕), 광천식당(대전) 순으로 나타남. 기획 브랜드와 메뉴 구성이 가장 같은 노포는 봉암식당(양주, 48년, 김치찌개 + 김치생삼겹)과 은주정(점심 김치찌개, 저녁 삼겹살 + 김치찌개)임. 모두 영업 중인 실제 상호라 이름은 쓰지 않고 구조와 운영 방식만 차용해야 함'),
    ('4', '권고 상호안은 [백운옥]임. 삼산옥이 있던 지명(백운면)에 <옥>을 붙여 삼산회관보다 한 세대 앞선 원형 가게로 읽히게 함. 구이 라인을 따로 낼 경우 [삼거리정육식당]을 병행 검토함. 확정 전 KIPRIS 43류 상표 조회와 동일 상호 영업점 확인이 선행돼야 함'),
]
r = write_table(ws, r, ['No', '내용'], concl, [6, 150], key_cols=1) + 1

ws.cell(row=r, column=1, value='조사 범위와 결과').font = F_S; r += 1
scope = [
    ('SBS 생방송투데이', '원자료_01, 공식_01', 'onlmenu 봇 확인 화면 → 방송 당일 기사, 공식 방송정보 게시판(today3_bd01, bd02)', '1차 35건 / 공식 71곳(77회 방영), 1차 미확인 상호 12건 보완', '봉암식당, 관사식당, 진로집, 명성옥, 굴다리식당'),
    ('KBS 생생정보', '원자료_02, 공식_02', 'menutong 봇 확인 화면 → 기사, 공식 회차 API(2017년 이후)', '1차 24곳 / 공식 회차 78건(상호 대조 18건)', '삼산옥, 태양생고기, 옥이이모네'),
    ('MBC 생방송오늘저녁', '원자료_03, 공식_03', 'mapmoa 403 → 기사, 공식 방송정보 게시판(evening_info)', '1차 36곳 / 공식 50건', '양평손두부, 광천식당, 대원식당'),
    ('SBS 생활의달인', '원자료_04, 공식_04', 'menutong 봇 확인 화면 → 공식 게시판, 다시보기 API', '1차 21곳 / 공식 13곳', '목노집, 한성불고기, 남실네'),
    ('MBN 전현무계획', '원자료_05, 공식_05', 'matzipmap 정상 / 공식 맛집기록 게시판(시즌3, 4), 클립 제목(시즌1, 2)', '1차 32곳(주인공 9곳) / 공식 168곳 중 김치요리 전문 0곳. 김치찌개 주인공은 오양식관 1곳', '대보식육식당, 호수식당, 부흥식당, 오양식관'),
    ('tvN 줄서는식당', '원자료_06', 'tvN 공식, wirbel 정상', '전체 150곳 중 김치요리 10곳', '삼산회관 교대본점(시즌1 13회), 안경할머니곱창'),
    ('맛있는녀석들', '원자료_07, 공식_07', 'iHQ 403, 나무위키 403 → TheTVDB, 맛집여지도, 유튜브 oEmbed', '1차 29건 / 공식 28회차', '보건옥, 진로집, 김북순큰남비집'),
    ('기타 방송(수요미식회, 3대천왕, 백반기행 등)', '원자료_08', 'mapmoa 403 → matzipmap, 기사', '62곳', '명월집, 은주정, 굴다리식당, 광화문집'),
    ('유튜브 맛집', '원자료_09', 'mapmoa 403 → matzipmap, 유튜브 검색 화면', '33곳', '경기식당, 은주정, 굴다리식당'),
    ('우슐랭(부산지방우정청 우체국 추천 맛집)', '원자료_10', 'mapmoa 403 → ushulang.com', '44곳(김치요리 전문 0곳)', '동부식육식당(옛 상호 시장옥), 본전집'),
    ('백년가게·오래가게', '원자료_11', 'mapmoa 403 → 공공데이터포털 백년가게 1,511곳', '58곳', '명월집, 은주정, 진로집, 삼강옥'),
    ('미쉐린 가이드', '원자료_12', 'mapmoa 403 → guide.michelin.com', '김치요리 주력 0곳, 인접 5곳, 상호 참고 22곳', '역전회관, 마포옥, 금돼지식당'),
]
r = write_table(ws, r, ['조사 범위', '파일', '접속과 대체 자료', '확인 규모', '주요 노포'], scope, [34, 20, 55, 38, 40], key_cols=1) + 1

ws.cell(row=r, column=1, value='유의 사항').font = F_S; r += 1
notes = [
    ('봇 확인 화면, 403 사이트는 우회하지 않았음. 해당 범위는 방송사 공식 사이트와 기사로 대체했고 근거 태그로 구분함',),
    ('세션 공용 웹 검색 한도(200회)가 조사 중간에 소진돼 일부 범위(맛있는녀석들, 유튜브, 미쉐린 후반)는 검색 보강이 덜 됨',),
    ('업력, 가격은 방송, 기사 시점 기준임. 현재 영업 여부는 대부분 확인 못함',),
    ('삼산회관은 tvN 줄서는식당 시즌1 13회(2022-04-18, 교대본점)와 SBS 생방송투데이 2021-08-31 맛의 승부사(양푼 김치찌개, 서초구 반포대로28길)에 방영됨 [원문확인-공식]. 교대본점은 polle에 폐점 표기, 본사 매장 목록 52곳에 교대점 없음 [검색요약]',),
    ('Excel 파일은 맑은 고딕, 굵은 서체 기준으로 작성함',),
]
r = write_table(ws, r, ['내용'], notes)
ws.column_dimensions['A'].width = 34

# ---------------- 2. 상호 후보 ----------------
ws = wb.create_sheet('2_상호후보')
r = title(ws, '서브 브랜드 상호 후보 (작성자 권고안)',
          '모든 후보는 실제 영업 상호를 그대로 쓰지 않고 구조만 차용함. 확정 전 KIPRIS 43류(음식점업) 조회와 네이버·카카오 동일 상호 영업점 확인 필요')
cands = [
    ('1 (권고)', '백운옥', '지명 + 옥', '삼산옥(진안 백운면 삼거리, 1960년대 개업)', '삼산회관 → 삼산옥 → 그 가게가 있던 백운면으로 이야기가 한 줄로 이어짐. <옥>은 개업연도 표본 70곳 중 옥 16곳의 13곳이 1959년 이전 개업이라 본 브랜드(회관, 1960년대 이후 이름)보다 한 세대 앞선 원형 가게로 읽힘', '김치찌개 주력(점심 1인). 옥은 국물 음식에 몰린 접미어라 찌개와 맞음', '백운(白雲)은 흔한 지명, 상호라 동일 상호 업소 존재 가능성 높음 [추론]. 상표 식별력 확인 필요'),
    ('2', '삼거리정육식당', '위치어 + 정육 + 식당', '삼산옥(삼거리 정육점 겸 생고기집), 대보식육식당, 동부식육식당', '삼산옥 원형(정육 겸업, 근 단위 생고기, 묵은지 쌈)을 그대로 업태로 가져옴. <삼>으로 시작해 삼산회관과 운이 맞음', '저녁 생고기 + 묵은지 구이(돼지김치구이) 라인', '고성 [삼거리식당](우슐랭) 등 동일 구조 상호 다수. 정육 겸업이 아니면 이름과 업태가 어긋남'),
    ('3', '한근집', '손님 입말 + 집', '삼산옥 근(600g) 단위 판매, 본전집(손님 말투가 상호), 호강식당', '주문할 때 손님이 하는 말("한 근 주세요")이 그대로 이름이 됨. CLAUDE.md 카피 원칙(고객이 실제 하는 말)과 맞음', '구이 라인, 2인 이상 저녁', '근 단위 표기는 2인 이상 주문을 전제로 해 점심 1인 수요와 어긋남. 동일 상호 확인 필요'),
    ('4', '시장옥', '장소 + 옥 (사라진 옛 상호)', '밀양 동부식육식당의 2대 상호 [시장옥](1938년 창업, 현재 간판에서 사라짐)', '실제로 쓰였다가 사라진 노포 이름이라 기준서의 "오래된 노포 상호 활용" 목적과 가장 직접 맞음. 시장 상권 출점 시 이름과 입지가 일치', '김치찌개 + 수육, 시장·오피스 복합 상권', '동부식육식당 측 권리, 동일 상호 영업점 여부 확인 필요. 시장 상권 밖에서는 이름 설득력이 약함'),
    ('5', '삼산식육식당', '본 브랜드 지명 + 식육식당', '대보식육식당(경산 1978), 동부식육식당, 거창고제식육식당', '본 브랜드와 같은 성(삼산)을 써서 가족 브랜드로 바로 읽힘. 식육식당은 영남 노포의 정육 겸업 구조', '생고기 구이 + 돼지찌개', '울산 남구 [외식명가 삼산정] 영업 중. 삼산 계열 이름은 상표 충돌 검토가 먼저임'),
]
r = write_table(ws, r, ['순위', '상호안', '구조', '모티브 노포', '이름이 주는 이야기', '맞는 메뉴, 포맷', '리스크와 확인 사항'],
                cands, [10, 16, 18, 34, 60, 30, 45], key_cols=2)
r += 1
ws.cell(row=r, column=1, value='판단 근거').font = F_S; r += 1
basis = [
    ('<옥>의 빈자리', '백년가게 1,511곳 중 [지명·숫자+옥] 김치요리 노포 0곳, 방송 김치요리 매장 중 옥 상호는 보건옥(을지로), 명성옥(전주, 묵은지찜), 김치옥(마곡, 최근 매장) 3곳. 경쟁 상호와 겹치지 않는 노포 어감 확보 가능'),
    ('<옥>과 메뉴', '표본상 옥은 설렁탕, 곰탕, 해장국, 냉면 등 국물 음식에 몰림. 김치찌개 주력이면 맞고, 구이 주력이면 <집>, <식당>이 덜 어긋남'),
    ('<회관>의 위치', '회관은 1962년 개업 2곳(역전회관, 진주회관)뿐이며 역전식당 → 역전회관처럼 규모를 키우며 붙인 이름. 본 브랜드(회관) 아래 서브 브랜드는 옥, 식당, 집으로 한 단계 앞선 원형으로 두는 구조가 자연스러움'),
    ('입말 상호의 지속성', '진로집(단골이 붙여 준 이름), 명월집(공무원이 지어 줌), 본전집(손님 말투)처럼 손님이 부르던 말이 간판이 된 집이 오래감'),
    ('창희옥과의 관계', '아모제 1차 브랜드 [창희옥]도 <옥> 구조임. 서브 브랜드를 <옥>으로 두면 같은 계열로 묶이고, 구이 라인은 <식당>, <집>으로 구분하는 안이 정리됨 [추론]'),
]
r = write_table(ws, r, ['항목', '내용'], basis, key_cols=1)

# ---------------- 3. 노포 모티브 통합 순위 ----------------
ws = wb.create_sheet('3_노포모티브_통합순위')
r = title(ws, '노포 모티브 통합 순위 (조사 범위 교차 집계 + 작성자 판단)',
          '언급 범위 수 = 각 프로그램 원자료의 매장 목록, 상세, TOP5 표에 등장한 조사 범위 수(자동 집계). 순위는 업력, 메뉴 근접도, 이야기, 언급 수를 함께 본 작성자 판단')
motifs = [
    ('삼산옥', '삼산옥', '전북 진안군 백운면 삼거리(백암리)', '1960년대(2006년 기준 40년째 / 1960년부터, 자료 불일치)', '돼지 생고기 구이(근 단위), 묵은지 쌈, 정육점 겸업', '지명 + 옥', '삼산회관 원형. 서브 브랜드 이야기의 출발점', '방영 회차, 현재 영업 여부(2025 기사 과거형 표현)'),
    ('봉암식당', '봉암식당', '경기 양주시 은현면', '48년(2020년 방송 제목)', '김치찌개, 김치생삼겹', '지명 + 식당', '김치찌개와 김치 생삼겹 2주력, 기획 브랜드와 구성이 가장 같은 노포', '가격, 인테리어, 현재 영업'),
    ('진로집', '진로집', '대전 중구 대흥동', '1969년 개업(1964년 표기도), 3대, 백년가게', '두부두루치기', '술 상표 + 집', '가장 많은 방송에 등장. 단골이 붙여 준 이름, 대폿집 계보', '개업연도 1964/1969, 상호 유래'),
    ('은주정', '은주정', '서울 중구 주교동(방산시장)', '1985년 또는 1986년, 백년가게(등록 상호 은주식당)', '점심 쌈 김치찌개, 저녁 삼겹살 + 김치찌개', '인명 + 정', '김치찌개와 돼지구이 2주력 시간대 운영의 선례', '개업연도'),
    ('굴다리식당', '굴다리식당', '서울 마포구 도화동(공덕역)', '1981년 [검색요약], 서울 오래가게 2025', '김치찌개, 제육볶음, 계란말이', '지형지물 + 식당', '메뉴 3종, 미리 끓여 두는 조리로 제공 시간 단축. 소형 유닛 기준', '개업연도'),
    ('명월집', '명월집', '인천 중구 중앙동3가', '1962년 또는 1966년', '석유곤로 양푼 김치찌개 백반, 셀프 무한리필', '한자 2음절 + 집', '공무원이 지어 준 상호 유래, 곤로·양푼 연출', '개업연도'),
    ('광천식당', '광천식당', '대전 중구 선화동', '약 44~45년, 3대', '두루치기 + 칼국수 사리', '지명 + 식당', '두루치기 한 메뉴와 정해진 먹는 순서', '방송 회차 일부'),
    ('보건옥', '보건옥', '서울 중구 주교동(을지로4가)', '1980년 개업으로 알려짐 [확인 필요]', '불고기, 생고기 김치찌개(정육점 출신)', '2음절 + 옥', '김치요리 노포 중 유일한 옥 상호. 정육 → 생고기 김치찌개 이력이 삼산옥과 같은 계보', '개업연도'),
    ('명성옥', '명성옥', '전북 전주시 덕진구', '확인 못함', '묵은지찜', '길상어 + 옥', '삼산옥과 같은 O옥 구조의 김치요리 집', '업력, 현재 영업'),
    ('경기식당', '경기식당', '서울 서대문구 충정로', '40년(영상 제목 기준)', '김치구이를 간판 메뉴로 내건 노포', '지명 + 식당', '돼지김치구이와 가장 직접 겹치는 노포', '가격, 개업연도, 외관'),
    ('목노집', '목노집', '서울 은평구', '50년 안팎', '무쇠 철판 돼지 살코기 + 대파, 김치볶음밥 마무리', '2음절 + 집(목로주점 어감)', '돼지김치구이 포맷과 직결', '현재 영업, 가격'),
    ('호수식당', '호수식당', '대전 중구', '50년', '냉삼 + 묵은지 + 콩나물 불판 구이(옛 메뉴명 삼겹로스)', '자연어 + 식당', '돼지김치구이에 가장 가까운 노포 메뉴 구성', '가격, 현재 영업'),
    ('양평손두부', '양평손두부', '경기 연천 대광리', '37년(2016년 방송)', '드럼통 철판 돼지고기 + 3년 묵은지 + 손두부(두루치기 삼합)', '지명 + 메뉴', '돼지김치구이 원형 포맷, 삼합 구성', '현재 영업'),
    ('대보식육식당', '대보식육식당', '경북 경산', '1978년부터', '돼지찌개 단일', '지명 + 식육식당', '정육 겸업 식육식당 구조, 단일 메뉴', '가격, 현재 영업'),
    ('동부식육식당', '동부식육식당', '경남 밀양 무안면', '1938년 창업, 3대(옛 상호 양산식당, 시장옥)', '돼지국밥', '사라진 옛 상호 시장옥(장소 + 옥)', '실제로 쓰였다 사라진 옥 상호', '2026년판 우슐랭 제외, 현재 영업'),
    ('관사식당', '관사식당', '전남 순천시 조곡동', '36년(2013년 방송 제목)', '김치요리(공식 게시판 기준)', '마을 이름(철도 관사) + 식당', '동네 역사에서 온 이름. 검색 노출이 적어 동일 상호 충돌 가능성 낮음 [추론]', '메뉴 세부, 현재 영업'),
    ('금돼지식당', '금돼지식당', '서울 중구 신당동', '미쉐린 빕 구르망 2019~2026', '돼지구이 + 6개월 묵은지 김치찌개 마무리', '길상어 + 식당', '구이 주력, 김치찌개 마무리 구성의 미쉐린 선례', '노포 아님'),
    ('광화문집', '광화문집', '서울 종로구 당주동', '1977년', '김치찌개, 제육, 계란말이', '지명 + 집', '1977년부터 메뉴 3종 유지, 유닛 표준화 기준', '현재 가격'),
    ('대원식당', '대원식당', '서울 용산구 삼각지', '36~40년(2019년)', '연탄 묵은지 돼지 두루치기 백반, 연탄 고등어', '한자 2음절 + 식당', '가게 앞 연탄불이 간판 구실', '개업연도'),
    ('한옥집', '한옥집', '서울 서대문구 냉천동', '"23년 전통" 표기(기준연도 미상)', '6개월 숙성 묵은지 김치찜, 1인분 주문', '건물 + 집', '최초 김치찜 이야기. 가맹 8곳, 공항 입점', '업력 기준연도'),
    ('엄마손김치찌개', '엄마손김치찌개', '전북 전주 효자동', '30~32년(2022년), 백년가게', '통 묵은지·통고기 김치찌개, 김치 물판', '호칭 + 메뉴', '테이블 3개 → 30개 성장, 김치 소매 겸업', '개업연도'),
    ('오양식관', '오양식관', '서울 중구', '확인 못함', '통돼지 김치두루찌개 10,000원', '2음절 + 식관', '전현무계획 김치찌개 주인공 1곳. <식관> 접미어', '개업연도'),
]
# 언급 범위 자동 집계
def norm(s):
    s = re.sub(r'\(.*?\)|\[.*?\]|<.*?>', '', s or '')
    s = re.sub(r'\s+', '', s)
    return s
prog_hits = defaultdict(set)
def names_of(t):
    hdr = t['header'] or []
    out = []
    if hdr and hdr[0] == '순위':
        out = [row[1] for row in t['rows'] if len(row) > 1]
    elif hdr and hdr[0] == '항목':
        out = [t['h3'] or '']
    else:
        idx = [k for k, h in enumerate(hdr) if ('매장' in h or h.strip() == '상호') and '구조' not in h]
        for row in t['rows']:
            out += [row[k] for k in idx if k < len(row)]
    return out
for t in T:
    for nm in names_of(t):
        for m in motifs:
            if m[1] in norm(nm) or m[1] in nm:
                prog_hits[m[0]].add(t['program'])
rows = []
for i, m in enumerate(motifs, 1):
    progs = sorted(prog_hits[m[0]])
    rows.append((i, m[1], m[2], m[3], m[4], m[5], len(progs), ', '.join(progs), m[6], m[7]))
r = write_table(ws, r, ['순위', '상호', '지역', '업력', '대표메뉴', '상호 구조', '언급 범위 수', '언급된 조사 범위', '모티브 포인트', '확인 필요'],
                rows, [6, 16, 26, 30, 40, 18, 10, 45, 45, 26], key_cols=2)

# ---------------- 4. 전체 매장 목록 ----------------
def colrole(h):
    h = h.replace(' ', '')
    if '구조' in h: return '상호 구조'
    if h in ('번호', 'No', 'No.', '순위') : return None
    if '매장' in h or h in ('상호',): return '매장명'
    if '업력' in h or '개업' in h: return '업력'
    if '메뉴' in h: return '메뉴'
    if '위치' in h or '지역' in h: return '위치'
    if '영업' in h or h == '현재': return '영업'
    if '근거' in h: return '근거'
    if any(k in h for k in ('방영', '회차', '채널', '출처', '등재', '지정', '시즌', '프로그램', '코너', '연도', '인증', '업로드', '방송')): return '방영'
    return '비고'
COLS = ['조사 범위', '파일', '구분', '방영·회차·출처', '매장명', '위치', '메뉴', '업력', '상호 구조', '영업', '근거', '비고']
store_rows = []; unnamed = []
for t in T:
    h2 = t['h2']; h3 = t['h3']; hdr = t['header']
    if not ('매장 목록' in h2 or '목록 표' in h2): continue
    roles = [colrole(h) for h in hdr]
    if '보완 결과' in h3: continue
    if '매장명' not in roles:
        for row in t['rows']:
            unnamed.append((t['program'], t['file'], h3, ' / '.join(f'{hdr[k]}: {v}' for k, v in enumerate(row) if k < len(hdr) and v)))
        continue
    if 'A' in ''.join(hdr) or '매장(메뉴' in ''.join(hdr):
        continue
    gubun = '상호 참고용' if ('참고' in h3 or '빕 구르망' in h3 or '상호 참고' in h3) else '김치요리·인접'
    if '빕 구르망' in h3: gubun = '상호 참고용(과거 등재)'
    for row in t['rows']:
        d = OrderedDict((k, []) for k in ['방영', '매장명', '위치', '메뉴', '업력', '상호 구조', '영업', '근거', '비고'])
        for k, v in enumerate(row):
            if k >= len(roles) or roles[k] is None or not v: continue
            role = roles[k]
            if role == '비고': v = f'{hdr[k]}: {v}'
            d[role].append(strip_md(v))
        if not d['매장명']: continue
        store_rows.append([t['program'], t['file'].replace('.md', ''), gubun] + [' / '.join(d[k]) for k in ['방영', '매장명', '위치', '메뉴', '업력', '상호 구조', '영업', '근거', '비고']])
ws = wb.create_sheet('4_전체매장목록')
r = title(ws, f'방송·가이드 소개 매장 전체 목록 ({len(store_rows)}행)', '각 파일 ③ 매장 목록 표를 그대로 모음. 1차 원자료와 공식 파일에 같은 매장이 중복될 수 있음. 열 이름은 통일하고 내용은 원문 그대로 둠')
write_table(ws, r, COLS, store_rows, [20, 22, 14, 34, 22, 24, 34, 18, 22, 12, 24, 30], key_cols=0, bold_cols=(5,))
ws.auto_filter.ref = f'A{r}:{get_column_letter(len(COLS))}{r + len(store_rows)}'
ws.freeze_panes = ws.cell(row=r + 1, column=6)

# ---------------- 5. 노포 상세 ----------------
FIELDS = ['방영', '위치', '대표메뉴와 가격', '개업연도, 업력', '현재 영업 여부', '상호 분석', '브랜드 컨셉', '인테리어', '메뉴 컨셉', '경쟁력', '근거']
def fieldrole(k):
    k2 = k.replace(' ', '')
    for f in FIELDS:
        if f.replace(' ', '') == k2: return f
    if '방영' in k2 or '프로그램' in k2 or '등재' in k2 or '출처' in k2 or '지정' in k2: return '방영'
    if '매장명' in k2: return None
    return '기타'
det_rows = []
for t in T:
    if not t['header'] or t['header'][0] != '항목' or len(t['header']) != 2: continue
    name = re.sub(r'^\s*[0-9]+(-[0-9]+)?\.\s*', '', t['h3'] or '').strip()
    d = OrderedDict((f, []) for f in FIELDS + ['기타'])
    for row in t['rows']:
        if len(row) < 2: continue
        role = fieldrole(row[0])
        if role is None: continue
        d[role].append(row[1] if role != '기타' else f'{row[0]}: {row[1]}')
    det_rows.append([t['program'], t['file'].replace('.md', ''), name] + [' / '.join(d[f]) for f in FIELDS + ['기타']])
ws = wb.create_sheet('5_노포상세')
r = title(ws, f'상위 노포 상세 분석 ({len(det_rows)}곳)', '상호, 브랜드 컨셉, 인테리어, 메뉴 컨셉, 경쟁력. 각 파일 ④ 상세 표를 그대로 옮김')
write_table(ws, r, ['조사 범위', '파일', '매장'] + FIELDS + ['기타'], det_rows,
            [18, 20, 26, 34, 18, 30, 26, 22, 40, 30, 36, 44, 40, 30, 30], key_cols=0, bold_cols=(3,))
ws.auto_filter.ref = f'A{r}:{get_column_letter(len(FIELDS) + 4)}{r + len(det_rows)}'
ws.freeze_panes = ws.cell(row=r + 1, column=4)

# ---------------- 6. 프로그램별 TOP5 ----------------
top_rows = []
for t in T:
    hdr = t['header']
    if not hdr or hdr[0] != '순위': continue
    for row in t['rows']:
        row = row + [''] * (len(hdr) - len(row))
        extra = ' / '.join(f'{hdr[k]}: {row[k]}' for k in range(5, len(hdr)) if row[k])
        reason = row[4] + (f' / {extra}' if extra else '')
        top_rows.append([t['program'], t['file'].replace('.md', ''), row[0], row[1], row[2], row[3], reason])
ws = wb.create_sheet('6_프로그램별_TOP5')
r = title(ws, '프로그램별 상호 모티브 후보 TOP5', '각 조사 담당이 고른 후보를 원문 그대로 모음')
write_table(ws, r, ['조사 범위', '파일', '순위', '상호', '지역', '업력', '모티브로 쓸 이유'], top_rows, [22, 20, 6, 26, 22, 28, 90], bold_cols=(4,))
ws.auto_filter.ref = f'A{r}:G{r + len(top_rows)}'

# ---------------- 7. 상호 패턴 ----------------
ws = wb.create_sheet('7_상호패턴')
r = title(ws, '상호 접미어 패턴', '조사 범위별 집계. 표본과 기준이 서로 달라 수치를 합산하지 않음')
summ = [
    ('백년가게 공식 목록', '1,511곳 전체(음식점 외 포함)', '식당 164, 집 154(음식점 추정 96), 정 23, 가든 22, 옥 15, 회관 12, 면옥 11, 상회 33(거의 도소매)'),
    ('개업연도 확인 노포', '70곳(서울미래유산 50 + 인천 오랜가게 20)', '옥·면옥 16곳 중 13곳이 1959년 이전 개업, 전부 국물 음식. 회관은 1962년 2곳뿐'),
    ('미쉐린 2026 한식 계열', '98곳', '37곳이 집 11, 옥 9, 면옥 5, 관 4, 식당 3, 가 3, 당 2로 끝남'),
    ('우슐랭', '322곳 집계', '식당 29, 정 8, 식육식당 7, 옥 5, 회관 0'),
    ('기타 방송 김치요리', '62곳', '식당 19, 집 11, 옥 0, 회관 1'),
    ('유튜브 김치요리', '33곳', '식당 16, 집 6, 정 1, 옥·회관·상회 0'),
    ('맛있는녀석들 김치요리', '29건', '집 5곳 최다, 옥은 보건옥 1곳. 집기·조리도구 상호 5곳(큰남비, 솥뚜껑, 양푼이, 연탄, 가마솥)'),
    ('SBS 생방송투데이 김치요리', '35건', '옥, 관, 회관, 상회 0건. 식당, 집, 정으로 끝남'),
    ('tvN 줄서는식당', '150곳', '옥 5곳은 모두 기획형, 실제 노포는 집, 식당, 할머니 구조. 회관은 삼산회관 1곳'),
]
r = write_table(ws, r, ['조사 범위', '표본', '집계'], summ, [26, 34, 110], key_cols=1) + 1
ws.cell(row=r, column=1, value='각 원자료의 패턴 표').font = F_S; r += 1
pat_rows = []
for t in T:
    if '패턴' not in t['h2']: continue
    hdr = t['header']
    for row in t['rows']:
        pat_rows.append([t['program'], t['h3'] or t['h2'], ' / '.join(f'{hdr[k]}: {v}' for k, v in enumerate(row) if k < len(hdr) and v)])
write_table(ws, r, ['조사 범위', '표', '내용'], pat_rows)

# ---------------- 8. 상호 미확인 방영분 ----------------
ws = wb.create_sheet('8_상호미확인_방영분')
r = title(ws, f'회차는 확인했으나 상호를 확인하지 못한 방영분 ({len(unnamed)}건)', '공식 회차 자료에는 상호가 없는 경우가 많음. 영상 대조로 채울 대상')
write_table(ws, r, ['조사 범위', '파일', '구분', '내용'], unnamed, [22, 22, 30, 120])

# ---------------- 9. 접속 결과 ----------------
acc = []
for t in T:
    if '접속' not in t['h2']: continue
    hdr = t['header']
    for row in t['rows']:
        acc.append([t['program'], t['file'].replace('.md', '')] + [' / '.join(f'{hdr[k]}: {v}' for k, v in enumerate(row) if k < len(hdr) and v)])
ws = wb.create_sheet('9_접속결과')
r = title(ws, '사이트 접속 결과와 대체 자료', '봇 확인 화면, 로그인, 캡차, 403은 우회하지 않음')
write_table(ws, r, ['조사 범위', '파일', '내용'], acc, [22, 22, 140])

for s in wb.worksheets:
    s.sheet_view.zoomScale = 90
wb.save(OUT)
print('stores', len(store_rows), 'details', len(det_rows), 'top', len(top_rows), 'unnamed', len(unnamed), 'access', len(acc))
print({m[0]: len(prog_hits[m[0]]) for m in motifs})
