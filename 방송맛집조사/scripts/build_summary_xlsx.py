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
s.line('장안옥: 방송 김치요리 노포 조사 결론', F_T)
s.line('작성 2026-12-18, 개정 2026-12-20(사용자 핸드오프 브리프 반영) / 근거: 방송·가이드 12개 범위 조사, 매장 450곳, 노포 상세 92곳 / 원자료는 저장소 방송맛집조사/20261218 폴더', F_N)
s.gap()
s.line('방송 노포 조사는 장안옥 결정을 뒷받침하므로, 상호는 서울 옥 노포의 시대감으로 설명하고, 메뉴는 김치구이 1주력 위계 안에서 보강하며, 고객용 스토리는 한양 김치로 써야 함', F_S, FILL_K)
s.gap()
s.table(['구분', '결론'], [
    ('확정 사항', '브랜드명 장안옥(長安屋), 디스크립터 한양식 김치요리 전문, 김치구이 29,000원~(2인 메인), 김치찌개 11,000~16,000원(점심), 위계 1주력 김치구이 + 사이드 오징어볶음 + 술상 [사용자 브리프]'),
    ('상호 근거', '서울 옥 노포는 1930~50년대 개업 국물집에 몰림(용금옥 1932, 청진옥 1937, 우래옥 1946 등). 한양식과 같은 시대감. 단 옥은 신규 브랜드에 흔해 구분은 장안과 김치 맛에서 나와야 함'),
    ('김치구이 메뉴명', '한양식 김치구이(2026-12-20 사용자 확정). 디스크립터 [한양식 김치요리 전문]과 같은 말을 메뉴명에 반복해 컨셉을 주문할 때마다 각인'),
    ('메뉴 보강', '김치구이 마무리(김치볶음밥, 칼국수 사리) / 오징어볶음 양념 근거 / 김치찌개 상단 구성(쌈 김치찌개) / 술상 계란말이'),
    ('스토리', '진안 삼산옥 장면은 내부 근거로만 두고, 고객용은 서울 김치(젓갈 약하게, 간 세지 않게)로 씀'),
    ('헤드카피 후보', '맵고 짠 김치 말고, 깔끔하고 깊은 김치 / 서울 김치로 굽습니다'),
])
s.gap()
s.line('조사에서 확인한 사실', F_S)
s.table(['항목', '내용'], [
    ('삼산옥 원형', '전북 진안군 백운면 삼거리(백암리)의 정육점 겸 돼지 생고기 구이집. 2006년 기준 40년째, 근 단위 판매, 묵은지 쌈 [대전일보 2006-08-07]. 김치찌개, 돼지김치구이는 기사에 없음'),
    ('삼산회관 방송', 'tvN 줄서는식당 시즌1 13회(2022-04-18, 교대본점), SBS 생방송투데이 2021-08-31(양푼 김치찌개) [공식 확인]'),
    ('김치구이 가격대', '삼산돼지김치구이 소 24,000 / 중 29,500 / 대 34,000원(2022-07), 2025년 소 28,000~29,000원. 정통집 소 27,000 / 중 34,000 / 대 41,000원'),
    ('서울 김치찌개 시세', '굴다리식당 11,000, 김북순큰남비집 12,000, 은주정 13,000, 뚱낙원 13,000, 광화문집 10,000원(카카오맵 2026-12-15). 16,000원대 단품은 없음'),
    ('상표 점검 대상', '경남 산청 [장안식당](흑돼지삼겹살, 우슐랭 2024~26) / 창성옥 개업연도 표기 불일치(브리프 1967, 서울미래유산 표본 1970)'),
])
s.gap()
s.line('사용자 확인 필요: ① 장안식당(산청) 43류 점검 포함 ② 창성옥 개업연도 표기 ③ 김치찌개 16,000원 상단 구성', F_B, FILL_Y)

# ============ 2. 상호 ============
s = Sheet(wb, '2_상호', [18, 40, 46])
s.line('상호: 장안옥 (長安屋)', F_T)
s.line('사용자 확정. 디스크립터 한양식 김치요리 전문. 한글 단독 출원, 한자는 디자인 요소로만 사용 [브리프]', F_N)
s.gap()
s.table(['항목', '조사 근거', '시사점'], [
    ('옥의 시대감', '개업연도 확인 노포 70곳 중 옥·면옥 16곳의 13곳이 1959년 이전 개업. 용금옥 1932, 잼배옥 1933, 청진옥 1937, 우래옥 1946, 마포옥 1950, 부민옥 1956', '옥은 도성 안 오래된 밥집 이름으로 읽혀 한양식과 맞음'),
    ('옥과 업종', '서울 옥 노포는 설렁탕, 곰탕, 해장국, 냉면 등 국물집이 대부분', '옥만으로는 김치구이가 연상되지 않음. 디스크립터가 업종을 알려야 함'),
    ('옥의 흔함', '신규 브랜드: 김치옥, 옥된장, 을지로전주옥(생생정보 1345회)', '구분은 장안과 서울식 김치 맛에서 나와야 함'),
], bold_cols=(1,))
s.gap()
s.line('상표·호칭 점검 대상', F_S)
s.table(['대상', '내용', '조치'], [
    ('장안식당', '경남 산청군 산청읍, 흑돼지삼겹살 13,000원. 우슐랭 2024~2026년판 연속 등재', '"장안" 포함 43류 전수 확인 시 함께 점검. 영업 중 노포라 부정경쟁 관점 확인'),
    ('창성옥', '브리프 용문시장 1967년 / 서울미래유산 표본 용산구 1970년', '창희옥 탈락 사유 문서의 개업연도 표기 통일'),
    ('장안동', '서울 동대문구 실재 지명 [추론]', '1호점이 장안동이 아니면 디스크립터로 의미를 먼저 잡음'),
], bold_cols=(1,))
s.gap()
s.line('탈락 상호(브리프): 자문밖, 창의옥, 창희옥, 무계옥, 침채옥, 화로재, 만수옥, 딤채(디스크립터), 한양식 김치두루치기 / 이 세션 검토 후 제외: 백운옥, 삼거리정육식당, 지난가을, 삼거리집, 한근집, 양푼집', F_B, FILL_Y)

# ============ 3. 메뉴 ============
s = Sheet(wb, '3_메뉴', [16, 24, 64])
s.line('메뉴: 김치구이 1주력 + 사이드 오징어볶음 + 술상', F_T)
s.line('3메뉴 병렬 금지(브리프). 아래는 위계 안에서 조사 근거로 보강한 내용', F_N)
s.gap()
s.table(['위계', '메뉴', '조사 근거와 판단'], [
    ('1주력', '한양식 김치구이\n29,000원~, 2인', '메뉴명 사용자 확정(2026-12-20). 디스크립터와 같은 말로 서울식 김치(깔끔하고 깊은 맛)를 메뉴에서 바로 알림. 29,000원은 삼산회관 소와 같은 선, 정통집 소보다 2,000원 높음. 프리미엄은 고기 부위, 김치 맛, 불판에서 보여야 함. 조리 참고: 목노집(무쇠 철판, 기름과 막 걷기, 살코기), 은주정(불판 홈에 마늘·참기름), 호수식당(냉삼 + 묵은지 + 콩나물)'),
    ('1주력 부속', '마무리\n김치볶음밥 또는 칼국수 사리', '별도 메뉴가 아니라 김치구이의 마지막 순서. 목노집, 싹쓰리솥뚜껑김치삼겹살(볶음밥), 광천식당, 진로집(칼국수 사리)'),
    ('사이드', '오징어볶음', '청와옥 구조(브리프). 진로집, 광천식당(오징어 두루치기), 별미볶음점(제육·오징어 직화). 양념 참고: 한성불고기(생활의달인 777회, 오이·감자 간 양념에 콩가루, 생강청). 두루치기 표기 금지'),
    ('점심 단품', '김치찌개\n11,000~16,000원', '서울 노포 11,000~13,000원대라 시작점은 맞음. 16,000원 단품은 조사 노포에 없어 구성으로 설명: 쌈 김치찌개(은주정, 쌈채소 5종 이상), 고기 추가, 반상. 서울식 맛: 광화문집(신김치 시원한 국물), 굴다리식당·보건옥(사골 육수), 보건옥(소면 사리). 숏폼 사극 포맷은 이 메뉴에 붙임'),
    ('술상', '계란말이', '굴다리식당, 광화문집, 명월집. 서울진(생활의달인 1029회): 계란 7개, 소금 한 꼬집, 약불에서 35번 말아 올림. 속 재료 없이 두껍게'),
    ('술상 검토', '묵은지 수육', '코끼리한상(생생정보 2463회), 산청흑돼지(1842회). 김치구이와 부위가 겹치지 않게 설계할 때만'),
], bold_cols=(1, 2))
s.gap()
s.line('위계 때문에 뺀 것: 생고기 한 근 구이·김치찜(두 번째 주력이 됨) / 두부 두루치기(명칭 금지, 사이드 중복) / 묵은지 포장 판매(메뉴 아닌 상품, 29·30류 상표 확인 후 검토)', F_B, FILL_Y)

# ============ 4. 브랜드 스토리 ============
s = Sheet(wb, '4_브랜드스토리', [22, 86])
s.line('브랜드 스토리', F_T)
s.gap()
s.line('헤드카피 후보: 맵고 짠 김치 말고, 깔끔하고 깊은 김치 / 서울 김치로 굽습니다 / 낮엔 김치찌개 한 그릇, 저녁엔 김치구이 한 판', F_S, FILL_K)
s.gap()
s.line('본문 초안 (매장 벽면, 메뉴판 첫 장)', F_S)
s.line('한양 김치는 젓갈을 아끼고 간을 세게 하지 않았습니다.\n맵고 짠 맛으로 덮지 않고, 배추 맛이 깊게 들도록 익혔습니다.\n장안옥은 그 김치로 굽고, 끓입니다.\n낮에는 김치찌개 한 그릇, 저녁에는 김치구이 한 판.', F_N)
s.gap()
s.line('스토리의 근거', F_S)
s.table(['항목', '내용'], [
    ('서울 김치', '서울·경기 김치는 왕실과 반가 음식문화 영향으로 정갈하게 발달. 젓갈 약하게, 간 세지 않게(농식품부 자료, 브리프)'),
    ('서울 옥 노포', '용금옥 1932, 청진옥 1937, 우래옥 1946 등 도성 안 국물집 이름(서울미래유산)'),
    ('서울 김치찌개 노포', '메뉴 3종 이하, 사골 육수, 미리 끓여 바로 냄, 계란말이(광화문집 1977, 굴다리식당 1981, 은주정 1985~86)'),
])
s.gap()
s.line('유의: 진안 삼산옥 장면(2026-12-18 초안)은 한양식과 맞지 않아 고객용에서 뺌, 내부 근거로만 둠 / 삼산회관, 삼산옥 상호는 고객용 문안에 쓰지 않음 / 업력, 창업 연도처럼 장안옥에 없는 숫자는 넣지 않음 / 왕실·궁중 표현은 메뉴가 궁중 음식이라는 오해를 줄 수 있어 본문에 쓰지 않고 숏폼 연출에서만 씀', F_B, FILL_Y)

# ============ 5. 노포 모티브 ============
s = Sheet(wb, '5_노포모티브', [6, 14, 18, 20, 28, 34])
s.line('노포 모티브 TOP 15', F_T)
s.line('여러 방송에 나온 횟수, 업력, 기획 메뉴와의 거리를 함께 본 판단. 모두 실제 영업 상호라 이름은 쓰지 않음', F_N)
s.gap()
motif = [
    ('1', '삼산옥', '전북 진안 백운면', '1960년대 개업', '정육 겸 생고기 구이, 묵은지 쌈', '삼산회관 원형. 내부 기획 근거'),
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
