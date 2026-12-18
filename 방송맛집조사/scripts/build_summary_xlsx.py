"""방송 김치요리 노포 통합본 v2: 보기용 7개 시트. 원자료 전체 표는 저장소 md 파일로만 둠."""
import json, re, sys, math, os
from collections import OrderedDict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

T = json.load(open(sys.argv[1], encoding='utf-8'))['tables']
OUT = sys.argv[2]
FILL_MD = sys.argv[3] if len(sys.argv) > 3 else None

FONT = '맑은 고딕'; NAVY = '1F3864'
F_H = Font(name=FONT, bold=True, color='FFFFFF', size=10)
F_B = Font(name=FONT, bold=True, size=10)
F_N = Font(name=FONT, size=10)
F_T = Font(name=FONT, bold=True, size=14, color=NAVY)
F_S = Font(name=FONT, bold=True, size=11, color=NAVY)
F_RED = Font(name=FONT, bold=True, size=10, color='C00000')
FILL_H = PatternFill('solid', fgColor=NAVY)
FILL_K = PatternFill('solid', fgColor='DDEBF7')
FILL_Y = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
CEN = Alignment(wrap_text=True, vertical='center', horizontal='center')

def text_w(s):
    return sum(2 if ord(ch) > 0x2E80 else 1 for ch in str(s))

def lines_needed(s, width):
    usable = max(width - 1.5, 4)
    n = 0
    for part in str(s).split('\n'):
        n += max(1, math.ceil(text_w(part) * 1.05 / usable))
    return n

class Sheet:
    def __init__(self, wb, name, widths, first=False):
        self.ws = wb.active if first else wb.create_sheet(name)
        self.ws.title = name
        self.widths = widths
        for j, w in enumerate(widths, 1):
            self.ws.column_dimensions[get_column_letter(j)].width = w
        self.r = 1
        self.ws.sheet_view.showGridLines = False
        self.ws.sheet_view.zoomScale = 100

    def _span_width(self, j, span):
        return sum(self.widths[j - 1:j - 1 + span])

    def line(self, text, font=F_N, fill=None, height_cols=None):
        n = len(self.widths)
        ws = self.ws
        if n > 1:
            ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=n)
        c = ws.cell(row=self.r, column=1, value=text)
        c.font = font; c.alignment = WRAP
        if fill: c.fill = fill
        ln = lines_needed(text, sum(self.widths))
        ws.row_dimensions[self.r].height = max(18, ln * 15 + 4) if font.size <= 11 else 24
        self.r += 1

    def gap(self):
        self.r += 1

    def table(self, headers, rows, bold_cols=(1,), red_first=False, fills=None):
        ws = self.ws
        for j, h in enumerate(headers, 1):
            c = ws.cell(row=self.r, column=j, value=h)
            c.font = F_H; c.fill = FILL_H; c.alignment = CEN; c.border = BOX
        ws.row_dimensions[self.r].height = max(20, max(lines_needed(h, self.widths[j - 1]) for j, h in enumerate(headers, 1)) * 15 + 4)
        top = self.r
        self.r += 1
        for i, row in enumerate(rows):
            mx = 1
            for j, v in enumerate(row, 1):
                c = ws.cell(row=self.r, column=j, value=v)
                c.alignment = WRAP; c.border = BOX
                c.font = F_B if j in bold_cols else F_N
                if red_first and i == 0: c.font = F_RED if j in bold_cols else F_B
                if fills and fills[i]: c.fill = fills[i]
                if v not in (None, ''):
                    mx = max(mx, lines_needed(v, self.widths[j - 1]))
            ws.row_dimensions[self.r].height = mx * 15 + 5
            self.r += 1
        return top

def clean(s):
    s = re.sub(r'\*\*|`', '', s or '')
    return s.strip()

wb = Workbook()

# ============ 1. 결론 ============
s = Sheet(wb, '1_결론', [16, 92], first=True)
s.line('삼산회관 서브 브랜드안: 방송 김치요리 노포 조사 결론', F_T)
s.line('작성 2026-12-18 / 근거: 방송·가이드 12개 범위 조사(원자료 12건, 공식 사이트 6건), 매장 655행, 노포 상세 92곳 / 원자료는 저장소 방송맛집조사/20261218 폴더', F_N)
s.gap()
s.line('삼산옥이 정육점 겸 생고기 구이집이었다는 사실을 바탕으로, 상호는 사람 이름을 건 [창희옥](본점)과 [창희식당](소형·확장 포맷)으로 두고 점심 김치찌개, 저녁 생고기 묵은지 구이 2부제로 열어야 함', F_S, FILL_K)
s.gap()
s.table(['구분', '결론'], [
    ('상호', '창희옥(본점, 로드샵) / 창희식당(소형 1인 식사형, 특수상권·확장 포맷). 2026-12-18 사용자 결정. 확정 전 KIPRIS 43류 조회 필요'),
    ('추가 메뉴', '① 생고기 한 근 묵은지 구이(저녁) ② 칼국수 사리·김치볶음밥 마무리(저녁) ③ 쌈 김치찌개(점심) ④ 묵은지 포장 판매'),
    ('브랜드 스토리', '진안 백운면 삼거리, 메뉴판 없이 고기를 근으로 끊어 굽고 지난가을 묵은지에 싸 먹던 집을 다시 엶'),
    ('헤드카피', '고기는 근으로, 김치는 묵은지로 / 점심엔 찌개 한 그릇, 저녁엔 고기 한 근'),
])
s.gap()
s.line('조사에서 확인한 사실', F_S)
s.table(['항목', '내용'], [
    ('삼산옥 원형', '전북 진안군 백운면 삼거리의 정육점 겸 돼지 생고기 구이집. 2006년 기준 40년째, 근(600g) 1만 3,000원, 묵은지 쌈 [대전일보 2006-08-07]. 김치찌개, 돼지김치구이는 기사에 없음'),
    ('삼산옥 방송', 'KBS 생생정보 방영 회차는 공식 사이트(2017년 이후 2,428회차)와 검색 모두에서 확인 못함. 2016년 이전 방영분일 가능성'),
    ('삼산회관 방송', 'tvN 줄서는식당 시즌1 13회(2022-04-18, 교대본점), SBS 생방송투데이 2021-08-31 맛의 승부사(양푼 김치찌개) [공식 확인]'),
    ('옥 상호', '노포 데이터에서는 드묾(백년가게 김치요리 0곳, 방송 김치요리 매장 4곳). 다만 신규 기획 브랜드에서는 김치옥, 옥된장처럼 흔해 접미어만으로는 차별화되지 않음'),
    ('옥의 시대감', '개업연도 확인 노포 70곳 중 옥·면옥 16곳의 13곳이 1959년 이전 개업. 회관은 1962년 2곳뿐(역전식당 → 역전회관 개명)'),
    ('가장 닮은 노포', '봉암식당(양주, 48년, 김치찌개 + 김치생삼겹), 은주정(방산시장, 점심 김치찌개 / 저녁 삼겹살 + 김치찌개)'),
    ('자주 나온 노포', '진로집(대전, 5개 범위), 은주정, 굴다리식당, 광천식당(각 3~4개 범위)'),
])
s.gap()
s.line('사용자 확인 필요: ① 창희옥, 창희식당 상표 조회 ② [창희] 이름의 유래를 스토리에 쓸지 ③ 삼산회관·삼산옥 이야기의 외부 사용 범위 ④ 15~17평에 고기 커팅 공간 확보 여부', F_B, FILL_Y)

# ============ 2. 상호 ============
s = Sheet(wb, '2_상호', [16, 30, 56])
s.line('브랜드 상호: 창희옥 / 창희식당', F_T)
s.line('2026-12-18 사용자 결정. 사람 이름 + 옥(본점), 사람 이름 + 식당(분점·확장형)', F_N)
s.gap()
s.table(['상호', '역할', '근거'], [
    ('창희옥', '본점, 로드샵 1호점. 점심 김치찌개, 저녁 생고기 묵은지 구이', '옥은 1959년 이전 원형 가게에 몰린 이름(개업연도 확인 노포 70곳 중 옥 16곳의 13곳). 같은 집의 원형으로 읽힘'),
    ('창희식당', '소형 1인 식사형, 특수상권(컨세션, 백화점), 2호점 이후 확장 매장', '식당은 전 시기에 고르게 쓰이고 앞말이 지명, 위치인 경우가 많음. 원형의 분점으로 읽힘. 역전식당 → 역전회관처럼 접미어로 단계를 나눈 노포 사례 있음'),
], bold_cols=(1,))
s.gap()
s.line('사람 이름 상호의 근거', F_S)
s.table(['노포', '구조', '내용'], [
    ('은주정', '인명 + 정', '서울 방산시장, 1985~86년. 점심 김치찌개, 저녁 삼겹살 + 김치찌개'),
    ('군자네', '인명 + 네', '서울 마포, 6~7개월 숙성 김치 고등어김치찜'),
    ('또순이네집', '별명 + 네 + 집', '전주 30여 년, 김치찜 1인분'),
    ('옥이이모네', '인명 + 이모네', '인천, 생고기 김치찌개'),
    ('김북순큰남비집', '인명 + 집기 + 집', '서울 신사동, 사골 김치찌개'),
    ('할매집', '호칭 + 집', '서울 종로, 1975년, 미쉐린 빕 구르망'),
], bold_cols=(1,))
s.gap()
s.line('유의: 옥은 신규 기획 브랜드에서 김치옥, 옥된장처럼 흔해 차별화는 앞말 [창희]와 매장 연출에서 나와야 함 / KIPRIS 43류와 동일 상호 영업점 확인 필요 / 검토 후 뺀 안: 백운옥, 삼거리정육식당, 지난가을, 삼거리집, 한근집, 양푼집', F_B, FILL_Y)

# ============ 3. 추가 메뉴 ============
s = Sheet(wb, '3_추가메뉴', [7, 24, 8, 34, 38])
s.line('추가할 메뉴', F_T)
s.line('현재 기획: 점심 돼지 김치찌개 10,000원, 저녁 돼지김치구이 2인 3만원부터, 돼지오징어 김치볶음, 계란말이(창희옥 덱 기준)', F_N)
s.gap()
s.line('우선 반영 4종', F_S)
s.table(['순위', '메뉴', '시간대', '근거 노포', '넣는 이유'], [
    ('1', '생고기 한 근 묵은지 구이\n(생삼겹·목살 600g + 묵은지 + 콩나물)', '저녁', '삼산옥(근 단위, 묵은지 쌈), 봉암식당(김치생삼겹), 은주정(저녁 삼겹살), 호수식당(냉삼 + 묵은지 + 콩나물)', '브랜드 스토리를 그대로 메뉴로 보여 줌. 양념형 돼지김치구이와 비양념형 생고기 구이로 저녁을 두 갈래로 나눔'),
    ('2', '마무리: 칼국수 사리, 김치볶음밥', '저녁', '광천식당·진로집(칼국수 사리), 목노집(철판 김치볶음밥), 보건옥(소면 사리)', '노포는 먹는 순서가 정해져 있음. 구이 → 사리 → 볶음밥으로 테이블 단가를 올림'),
    ('3', '쌈 김치찌개\n(쌈채소 3~5종 + 쌈장)', '점심', '은주정(쌈 싸 먹는 김치찌개), 삼산옥(묵은지 쌈)', '1만원 김치찌개 시장에서 가격이 아닌 먹는 방식으로 구분. 사진에 남는 장면'),
    ('4', '묵은지 포장 판매\n(1kg, 2kg)', '종일', '엄마손김치찌개(김치 물판), 동부식육식당(김치 매일 담금)', '매장 숙성 묵은지의 증거이자 추가 매출. 브랜드를 집으로 가져가게 함'),
], bold_cols=(2,))
s.gap()
s.line('검토 메뉴 (시제품 결과 보고 결정)', F_S)
s.table(['', '메뉴', '시간대', '근거 노포', '판단'], [
    ('-', '돼지·고등어 반반 묵은지찜', '점심', '군자네, 웰빙김치찜, 골목집, 한옥집', '업력 30년 이상 방송 노포가 가장 많은 메뉴. 찜 시간이 길어 사전 찜 후 데우는 방식 검증 필요'),
    ('-', '두부 두루치기', '저녁', '진로집(1969, 원조), 양평손두부(두루치기 삼합)', '돼지오징어 김치볶음과 겹침. 둘 중 하나만 둠'),
    ('-', '김치말이국수', '점심', '싹쓰리솥뚜껑김치삼겹살, 송정집(김치찌개 국수)', '여름 비수기 1인 면 메뉴로 보류'),
], bold_cols=(2,))
s.gap()
s.line('운영 원칙: 메뉴판은 점심 2~3종, 저녁 3~4종(굴다리식당, 광화문집 3종 40년 운영) / 오후 5시 전후로 메뉴 전환(은주정) / 점심 찌개는 미리 끓여 바로 냄(굴다리식당) / 계란말이는 속 재료 없이 두껍게', F_B, FILL_Y)

# ============ 4. 브랜드 스토리 ============
s = Sheet(wb, '4_브랜드스토리', [24, 84])
s.line('브랜드 스토리', F_T)
s.gap()
s.line('헤드카피 후보: 고기는 근으로, 김치는 묵은지로 / 점심엔 찌개 한 그릇, 저녁엔 고기 한 근 / 한 근 끊어 드릴까요?', F_S, FILL_K)
s.gap()
s.line('본문 (매장 벽면, 메뉴판 첫 장)', F_S)
story = ('진안 백운면 삼거리에 고깃집이 하나 있었습니다.\n'
         '메뉴판이 따로 없었습니다. 몇 분이세요, 묻고는 고기를 근으로 끊어 냈습니다.\n'
         '덩어리에서 칼로 썰어 불판에 올리고, 지난가을 담근 묵은지에 싸 먹었습니다.\n'
         '유리창에는 빨간 글씨로 "생고기", 식탁에는 파란 타일.\n'
         '그 집을 서울 한복판에 다시 엽니다.\n'
         '낮에는 그 묵은지로 찌개를 끓이고, 밤에는 고기를 근으로 굽습니다.\n'
         '창희옥.')
s.line(story, F_N)
s.gap()
s.line('매장에 옮길 장치', F_S)
s.table(['장치', '적용'], [
    ('유리창 붉은 글씨 "생고기"', '파사드 유리창 시트 문구. 간판보다 먼저 보이게 함 (삼산옥 원문 확인)'),
    ('파란 타일 식탁', '1인석 바 테이블 상판. 사진에 남는 색 (삼산옥 원문 확인)'),
    ('정육 쇼케이스, 근 저울', '계산대 옆 소형 쇼케이스. 저녁 고기를 손님 앞에서 근으로 달아 냄'),
    ('묵은지 숙성 항아리', '숙성일 표기 라벨. 포장 판매와 연결'),
    ('양은냄비, 양푼', '점심 1인 김치찌개 그릇 (명월집, 김북순큰남비집)'),
])
s.gap()
s.line('스토리의 근거 (확인된 사실만 사용)', F_S)
s.table(['항목', '내용'], [
    ('위치, 업력', '전북 진안군 백운면 삼거리. 2006년 기준 40년째 [대전일보 2006-08-07]. 소진공 자료는 1960년부터로 적어 6년 차이'),
    ('판매 방식', '정육점 겸업. 덩어리 고기를 칼로 썰어 구움. 주문 없이 인원수대로 근 단위로 냄. 2006년 한 근 1만 3,000원'),
    ('곁들임', '직접 담근 배추김치, 전년 가을 묵은지, 참기름 소금, 집된장'),
    ('매장', '유리창 붉은 페인트 "생고기", 파란 타일 식탁, 정육점 함께 운영'),
    ('현재', '2025년 기사가 과거형으로 적어 폐업 가능성 있음. 현장 확인 필요'),
])
s.gap()
s.line('유의: 고객용 문안에 삼산회관, 삼산옥 상호를 직접 쓰지 않음 / 40년, 1960년대 같은 업력 숫자는 창희옥 업력으로 오해될 수 있어 넣지 않음 / 진안 현장 답사로 옛 사진과 건물 확인 시 근거 보강', F_B, FILL_Y)

# ============ 5. 노포 모티브 ============
s = Sheet(wb, '5_노포모티브', [6, 14, 18, 20, 28, 34])
s.line('노포 모티브 TOP 15', F_T)
s.line('여러 방송에 나온 횟수, 업력, 기획 메뉴와의 거리를 함께 본 판단. 모두 실제 영업 상호라 이름은 쓰지 않음', F_N)
s.gap()
motif = [
    ('1', '삼산옥', '전북 진안 백운면', '1960년대 개업', '정육 겸 생고기 구이, 묵은지 쌈', '삼산회관 원형. 스토리 출발점'),
    ('2', '봉암식당', '경기 양주 은현면', '48년(2020)', '김치찌개, 김치생삼겹', '기획 구성과 가장 같은 노포'),
    ('3', '은주정', '서울 중구 방산시장', '1985~86년', '점심 쌈 김치찌개, 저녁 삼겹살 + 김치찌개', '시간대 2부제, 쌈 김치찌개'),
    ('4', '진로집', '대전 중구 대흥동', '1969년, 3대, 백년가게', '두부두루치기, 칼국수 사리', '가장 많은 방송에 등장. 단골이 붙인 이름'),
    ('5', '굴다리식당', '서울 마포구 도화동', '1981년 [검색요약]', '김치찌개, 제육, 계란말이', '메뉴 3종, 미리 끓여 바로 냄'),
    ('6', '호수식당', '대전 중구', '50년', '냉삼 + 묵은지 + 콩나물 불판', '생고기 묵은지 구이의 원형'),
    ('7', '보건옥', '서울 중구 을지로4가', '1980년 [확인 필요]', '불고기, 생고기 김치찌개, 소면 사리', '김치요리 노포 중 드문 옥 상호, 정육 출신'),
    ('8', '명월집', '인천 중구', '1962 또는 1966년', '석유곤로 양푼 김치찌개 백반', '공무원이 지어 준 이름, 양푼 연출'),
    ('9', '광천식당', '대전 중구 선화동', '약 45년, 3대', '두루치기 + 칼국수 사리', '정해진 먹는 순서'),
    ('10', '목노집', '서울 은평구', '50년 안팎', '무쇠 철판 돼지 + 대파, 김치볶음밥', '볶음밥 마무리'),
    ('11', '경기식당', '서울 서대문 충정로', '40년', '김치구이 간판 메뉴', '돼지김치구이와 직접 겹침'),
    ('12', '대보식육식당', '경북 경산', '1978년', '돼지찌개 단일', '식육식당 구조'),
    ('13', '양평손두부', '경기 연천 대광리', '37년(2016)', '돼지 + 3년 묵은지 + 손두부 두루치기 삼합', '두부 두루치기 검토 근거'),
    ('14', '엄마손김치찌개', '전북 전주 효자동', '30~32년, 백년가게', '통 묵은지 김치찌개, 김치 물판', '묵은지 포장 판매'),
    ('15', '금돼지식당', '서울 중구 신당동', '미쉐린 빕 구르망', '돼지구이 + 6개월 묵은지 김치찌개', '구이 후 찌개 마무리 선례'),
]
s.table(['순위', '상호', '지역', '업력', '대표메뉴', '가져올 점'], motif, bold_cols=(2,))

# ============ 6. 방송 매장 목록 ============
def colrole(h):
    h = h.replace(' ', '')
    if '구조' in h: return None
    if '매장' in h or h == '상호': return 'name'
    if '메뉴' in h or '코너제목' in h: return 'menu'
    if '위치' in h or '지역' in h: return 'loc'
    if any(k in h for k in ('방영', '회차', '채널', '출처', '등재', '지정', '시즌', '프로그램', '코너', '업로드', '방송')): return 'air'
    return None
def short_air(v):
    d = re.findall(r'\d{4}[-.]\d{1,2}(?:[-.]\d{1,2})?', v)
    e = re.findall(r'(?:시즌\s*\d+\s*)?\d+회', v)
    out = []
    if d: out.append(d[0])
    if e: out.append(e[0])
    if not out:
        out.append(v[:24])
    return ' / '.join(out)
def short_loc(v):
    v = re.sub(r'\[.*?\]|\(.*?\)', '', v).strip()
    parts = v.split()
    return ' '.join(parts[:3])
def short_menu(v):
    v = re.sub(r'\[.*?\]', '', v).strip()
    if text_w(v) <= 56: return v
    cut = ''
    for seg in re.split(r'(?<=[,/])\s*', v):
        if text_w(cut + seg) > 56: break
        cut += seg + ' '
    return (cut.strip().rstrip(',/') or v[:28])
def nkey(n):
    n = re.sub(r'\(.*?\)|\[.*?\]|<|>', '', n)
    return re.sub(r'\s+|본점|점$', '', n)

PROGNAME = {'기타 방송(수요미식회, 3대천왕, 백반기행 등)': '기타 방송', '우슐랭(우체국 추천 맛집)': '우슐랭', '백년가게·오래가게': '백년가게'}
seen = OrderedDict()
for t in T:
    if not ('매장 목록' in t['h2'] or '목록 표' in t['h2']): continue
    h3 = t['h3'] or ''
    if '참고' in h3 or '빕 구르망' in h3 or '보완 결과' in h3: continue
    roles = [colrole(h) for h in t['header']]
    if 'name' not in roles: continue
    if any('매장 A' in h or '매장(메뉴' in h for h in t['header']): continue
    official = t['file'].startswith('공식')
    for row in t['rows']:
        d = {'air': [], 'name': [], 'loc': [], 'menu': []}
        for k, v in enumerate(row):
            if k < len(roles) and roles[k] and v: d[roles[k]].append(clean(v))
        name = ' '.join(d['name']).strip()
        if not name or any(k in name for k in ('확인 못함', '미확인', '가려짐', '비공개', '미조회', '같은 집', '외 3곳')): continue
        prog = PROGNAME.get(t['program'], t['program'])
        key = (prog, nkey(name))
        rec = (prog, short_air(' '.join(d['air'])), re.sub(r'\[.*?\]', '', name).strip(), short_loc(' '.join(d['loc'])), short_menu(' '.join(d['menu'])))
        if key not in seen or official:
            seen[key] = rec
fill_rows = []
if FILL_MD and os.path.exists(FILL_MD):
    for line in open(FILL_MD, encoding='utf-8'):
        if not line.startswith('|') or '---' in line: continue
        c = [clean(x) for x in line.strip().strip('|').split('|')]
        if len(c) < 8 or c[0] in ('No', '번호'): continue
        name, verdict = c[5], c[7]
        if not name or '확인 못함' in name: continue
        prog = PROGNAME.get(c[1], c[1])
        air = ' / '.join(x for x in (c[2], c[3]) if x)
        key = (prog, nkey(name))
        if key not in seen:
            seen[key] = (prog, air, f'{name} [{verdict.strip("[]")}]', short_loc(c[6]), short_menu(c[4]))
            fill_rows.append(key)
rows = sorted(seen.values(), key=lambda x: (x[0], x[1]))
s = Sheet(wb, '6_방송매장목록', [18, 20, 22, 22, 40])
s.line(f'방송·가이드에 나온 김치요리 매장 ({len(rows)}곳)', F_T)
s.line('김치찌개, 김치찜, 두루치기, 돼지김치구이와 인접 메뉴. 같은 방송의 중복은 하나로 합침. 상호 참고용 노포와 상세 분석은 저장소 원자료 파일 참조' + (f' / 상호 보완 {len(fill_rows)}곳 포함(검색으로 찾은 상호, 판정 표기)' if fill_rows else ''), F_N)
s.gap()
top = s.table(['방송', '방영일·회차', '매장명', '지역', '메뉴'], rows, bold_cols=(3,))
s.ws.auto_filter.ref = f'A{top}:E{s.r - 1}'
s.ws.freeze_panes = s.ws.cell(row=top + 1, column=1)

# ============ 7. 조사 범위 ============
s = Sheet(wb, '7_조사범위', [22, 30, 30])
s.line('조사 범위와 자료', F_T)
s.line('봇 확인 화면, 403 사이트는 우회하지 않고 방송사 공식 사이트와 기사로 대체함. 웹 검색 한도(200회)가 중간에 소진돼 일부 범위는 보강이 덜 됨', F_N)
s.gap()
s.table(['범위', '사용한 자료', '확인 규모'], [
    ('SBS 생방송투데이', '공식 방송정보 게시판, 방송 당일 기사', '공식 71곳(77회 방영)'),
    ('KBS 생생정보', '공식 회차 API(2017년 이후), 기사', '1차 24곳, 공식 78회차'),
    ('MBC 생방송오늘저녁', '공식 방송정보 게시판, 기사', '1차 36곳, 공식 50건'),
    ('SBS 생활의달인', '공식 게시판, 다시보기 API', '1차 21곳, 공식 13곳'),
    ('MBN 전현무계획', '공식 맛집기록 게시판, matzipmap', '1차 32곳, 공식 168곳 중 인접 14곳'),
    ('tvN 줄서는식당', 'tvN 공식, wirbel 모음', '150곳 중 김치요리 10곳'),
    ('맛있는녀석들', 'TheTVDB, 맛집여지도, 유튜브 oEmbed', '29건'),
    ('기타 방송', '수요미식회, 3대천왕, 백반기행(matzipmap)', '62곳'),
    ('유튜브 맛집', 'matzipmap, 유튜브 검색 화면', '33곳'),
    ('우슐랭', '부산지방우정청 우체국 추천 맛집(ushulang.com)', '44곳'),
    ('백년가게', '공공데이터포털 백년가게 1,511곳', '58곳'),
    ('미쉐린 가이드', 'guide.michelin.com', '김치요리 0곳, 인접 5곳'),
])
s.gap()
s.line('원자료 위치: GitHub grandnim-wq/Claude, 브랜치 claude/eager-newton-prmyd4, 폴더 방송맛집조사/20261218 (원자료_01~12, 공식_01~07, 상호미확인_목록, 브랜드안 md)', F_N)

for w in wb.worksheets:
    w.page_setup.orientation = 'landscape'
    w.page_setup.fitToWidth = 1
    w.sheet_properties.pageSetUpPr.fitToPage = True
    w.page_setup.fitToHeight = 0
wb.save(OUT)
print('sheets', wb.sheetnames, 'stores', len(rows), 'filled', len(fill_rows))
