# 사용자 v2 수정본(15쪽)에 검토 결과를 반영한다. 사용: python3 fix_v2.py <입력 pptx> <출력 pptx> <노트 백업 md>
import sys
from pptx import Presentation
from fixlib import rep

src, dst, notes_md = sys.argv[1], sys.argv[2], sys.argv[3]
prs = Presentation(src)
log = []


def R(n, old, new, count=1):
    rep(prs, n, old, new, count=count, log=log)


# ---- 2쪽: 연도 띠와 헤드라인 ----
R(2, "2028 : LA올림픽 전략 달성", "2028 : LA올림픽 전략 1년차 확장")
R(2, "랜드마크 매장을 구축하여, 추후", "랜드마크 매장을 구축하고, 추후")

# ---- 3쪽: ③ 명칭, 용어 ----
R(3, "퓨전일식", "퓨전양식")
R(3, "일본식커리", "일본카레")
R(3, "리브랜딩 / 체인징", "리브랜딩 / 브랜드 교체")
# 3쪽 하단 상자: 사용자 문장은 두고 목표 한 줄을 아래에 덧붙임
import copy
from fixlib import paragraphs
for p3 in paragraphs(prs.slides[2]):
    if "".join(r.text for r in p3.runs) == "파일럿샵 투자 각 5억, 랜드마크 1호점 확보":
        first = p3.runs[0]
        p3.add_line_break()
        nr = p3.add_run()
        nr.text = "목표 : 월매출 1.2억, 월 순이익 1,500만"
        if first._r.rPr is not None:
            old = nr._r.rPr
            if old is not None: nr._r.remove(old)
            nr._r.insert(0, copy.deepcopy(first._r.rPr))
        log.append((3, "하단 상자", "목표 한 줄 추가", 1))

# ---- 2쪽 번호 뒤 공백 ----
R(2, "1)퓨처랩 사업부 포지셔닝", "1) 퓨처랩 사업부 포지셔닝")
R(2, "2)사업 전개 방향", "2) 사업 전개 방향")
R(2, "1.랜드마크", "1. 랜드마크")
R(2, "2.백화점 브랜드", "2. 백화점 브랜드")
R(2, "3.컨세션 포트폴리오", "3. 컨세션 포트폴리오")
R(3, "함박 스테이크", "함박스테이크")
R(3, "담아주는보울", "담아 주는 보울")

# ---- 4쪽 ----
R(4, "① 신규 한식브랜드", "① 신규 한식 브랜드")
R(4, "② 신규 양식브랜드", "② 신규 양식 브랜드")
R(4, "레거시(오므토)유지", "레거시(오므토) 유지")
R(4, "1)시장 트렌드 / 2)퓨처랩 팀노하우 / 3)아모제 노하우", "1) 시장 트렌드 / 2) 퓨처랩 팀 노하우 / 3) 아모제 노하우")
R(4, "수요가 확인된 시장 퓨처랩 및 아모제의 노하우의 교집합", "수요가 확인된 시장과 퓨처랩 및 아모제 노하우의 교집합")
R(4, "덥밥,야끼,스프", "덮밥, 야끼, 스프")
R(4, "코코이치방야", "코코이찌방야")
R(4, "자사 8개 / 가맹 10개", "자사 브랜드 8개 / 가맹 브랜드 10개")

# ---- 6쪽: 13,900원은 코지하우스 스테이크 가격(조사 파일) ----
R(6, "객단가 : 13,900원", "스테이크 : 13,900원")
R(6, "코지하우스 객단가 기준", "코지하우스 스테이크 가격 기준")

R(6, "디트로이트피자 + 파스타", "디트로이트 피자 + 파스타")
R(6, "1. 중저가 패밀리 레스토랑 시장 포지셔닝", "1. 중저가 패밀리레스토랑 시장 포지셔닝")
R(6, "패밀리 레스토랑 포지셔닝", "패밀리레스토랑 포지셔닝")

# ---- 7쪽 ----
R(7, "구축해야한 단계로", "구축해야 하는 단계로")
R(7, "새롭게 구축해가야 함", "새롭게 구축해 가야 함")

# ---- 8쪽 ----
R(8, "코코이치방야", "코코이찌방야")
R(8, "일본카레 시장을 접목하여 구매주기를 최소화 해야함", "일본카레 시장에 진입하여 구매주기를 단축해야 함")
R(8, "오무토 에 새로운 스토리 부여OR", "오므토에 새로운 스토리 부여 OR")
R(8, "신규브랜드 런칭", "신규 브랜드 런칭")
R(8, "이름도 바꾸는 전면 리브랜딩", "이름도 바꾸는 리브랜딩")

# ---- 9쪽 ----
R(9, "리뉴얼을 목표로함", "리뉴얼하는 것을 목표로 함")
R(9, "Soul Origin은 MALL소형 매장에서", "Soul Origin이 MALL 소형 매장에서")
R(9, "웜보울 , 랩", "웜보울, 랩")

# ---- 10쪽 ----
R(10, "가맹점으로 운영하면 노하우를 쌓는", "가맹점으로 운영하며 노하우를 쌓는")
R(10, "외식시장에서 핫한 성장기 도입 브랜드를", "외식 시장에서 핫한 성장기 진입 초기 브랜드를")
R(10, "1. 도입기 유망 브랜드를 지속서칭", "1. 성장기 초기 브랜드를 지속 서칭")
R(10, "외식 시장 성장기 도입 브랜드", "외식 시장 성장기 진입 초기 브랜드")
R(10, "자사브랜드 기획", "자사 브랜드 기획")

# ---- 11쪽: 가맹점 투자를 10쪽(2.5억)에 맞춤, 헤드라인과 배너 시점 통일 ----
R(11, "나머지는 2027년에 준비해야 함", "나머지는 2027년 하반기에 준비해야 함")
R(11, "27년 상반기에는 신규 브랜드 2개 런칭하고", "2027년 상반기에는 신규 브랜드 2개를 런칭하고")
R(11, "리뉴얼과 가맹운영은 2027년 하반기 준비", "리뉴얼과 가맹운영은 하반기 준비")

# ---- 12쪽 ----
R(12, "2027년은 신규 2개 브랜드는 상반기 중 오픈하여 랜드마크화, 하반기에는",
  "2027년은 신규 2개 브랜드를 상반기 중 오픈하여 랜드마크화하고, 하반기에는")
R(12, "준비하는걸 목표로 함", "준비하는 것을 목표로 함")
R(12, "1월 : 메뉴 개발자 2명(한식, 양식)", "1~2월 : 메뉴 개발자 2명")
R(12, "2월 : 직영팀장", "2~3월 : 직영팀장")
R(12, "추가OT : 디자인 1명", "5월 : 디자인 1명 (외주 후)")
# 12쪽 인력 상자: 4줄이 상자 폭 안에 들도록 12pt → 11pt
from pptx.util import Pt
from fixlib import _frames
for tf in _frames(prs.slides[11].shapes):
    if "메뉴 개발자 2명" in tf.text and "마케터" in tf.text:
        for pp in tf.paragraphs:
            for r in pp.runs:
                r.font.size = Pt(11)
        log.append((12, "인력 상자", "글자 11pt", 1))


# ---- 13쪽 ----
R(13, "운영팀장 1명", "직영팀장 1명")
R(13, "메뉴 개발 1월, 운영 2월, 마케팅 3월 채용", "메뉴 개발 1~2월, 직영 운영 2~3월, 마케팅 3월 채용")
R(13, "(디자인 외주)", "(디자인 외주, 5월 채용)")

# ---- 14쪽 ----
R(13, "2.직영 운영", "2. 직영 운영")
R(13, "4.손익 개선", "4. 손익 개선")
R(14, "트랜드 분석", "트렌드 분석")
R(14, "3.손익관리 (BEP) 집계", "3. 손익관리(BEP) 집계")
R(14, "5.직원 채용 및 스케줄관리", "5. 직원 채용 및 스케줄 관리")
R(14, "4. 사업 전개관련", "4. 사업 전개 관련")
R(14, "5.출점 예정지", "5. 출점 예정지")
R(14, "1. 브랜드 별 시그니처", "1. 브랜드별 시그니처")
R(14, "5.브랜드 별 AI SEO", "5. 브랜드별 AI SEO")
R(11, "백화점MD", "백화점 MD", count=None)

# ---- 15쪽 ----
R(15, "보증금 약3억은 회수 자산) / 손실 상한",
  "보증금 약 3억은 회수 자산) / 1곳 목표 월매출 1.2억, 월 순이익 1,500만 / 손실 상한 협의")
R(15, "메뉴 개발 2명(1월)", "메뉴 개발 2명(1~2월)")
R(15, "운영팀장·주방실장", "직영팀장·주방실장")
R(15, "이후 운영 부관 주관 논의", "이후 운영 주관 부서 논의")
R(15, "안국·북촌·성수 점포 계약", "안국·북촌 or 잠실·여의도 점포 계약")

# ---- 11쪽 ⑤ 메가프랜차이즈 행의 투자 금액만 2.5억으로 (같은 문구가 ④에도 있어 표에서 직접) ----
s11 = prs.slides[10]
done = 0
for sh in s11.shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            if "메가프랜차이즈" in row.cells[0].text_frame.text:
                for p in row.cells[1].text_frame.paragraphs:
                    for r in p.runs:
                        if "2억원" in r.text:
                            r.text = r.text.replace("2억원", "2.5억원"); done += 1
                    t = "".join(r.text for r in p.runs)
                    if done == 0 and "약 2억원" in t:
                        from fixlib import _replace_in_par
                        if _replace_in_par(p, "약 2억원", "약 2.5억원"): done += 1
assert done == 1, done
log.append((11, "⑤ 약 2억원", "약 2.5억원", done))

# ---- 8쪽 차트 범주 표기 통일 ----
from pptx.chart.data import CategoryChartData
for sh in prs.slides[7].shapes:
    if getattr(sh, "has_chart", False) and sh.has_chart:
        ch = sh.chart
        cats = [str(c) for c in ch.plots[0].categories]
        if any("코코이치방야" in c for c in cats):
            cd = CategoryChartData()
            cd.categories = [c.replace("코코이치방야", "코코이찌방야") for c in cats]
            for ser in ch.plots[0].series:
                cd.add_series(ser.name, list(ser.values))
            ch.replace_data(cd)
            log.append((8, "차트 범주", "코코이찌방야", 1))

# ---- 슬라이드 노트: 본문과 어긋나는 옛 메모라 백업하고 비움 ----
out = ["# 33 통합본 v2 슬라이드 노트 백업 (2026-12-21)", "",
       "본문을 사용자가 다시 쓴 뒤 노트가 옛 숫자와 옛 계획으로 남아 있어 덱에서는 비우고 여기에 보관함.", ""]
for i, s in enumerate(prs.slides, 1):
    if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
        t = s.notes_slide.notes_text_frame.text
        if t.strip():
            out += [f"## {i}쪽", "", t.strip(), ""]
            s.notes_slide.notes_text_frame.text = ""
open(notes_md, "w").write("\n".join(out))

prs.save(dst)
for l in log:
    print(l)
print("edits", len(log))
