# 사용자 수정본 V3(2026-12-22)를 기준 파일로 삼아 직접 고친다(빌드 스크립트로 다시 끼우면 사용자 수정이 사라짐).
# 사용: python3 fix_v3_user.py <입력 pptx> <출력 pptx>
import sys, copy
from pptx import Presentation
from pptx.chart.data import CategoryChartData
import fixlib
src, out = sys.argv[1:3]
prs = Presentation(src)
FIX = {
 4: [("썸네일을 누르면 영상으로 연결됨", "썸네일을 누르면 영상으로 연결됨)")],
 6: [("석암생소금구이, 달맞이바베큐", "석암생소금구이, 달맞이광장바베큐"), ("최신 외식 트랜드로", "최신 외식 트렌드로"), ("부여해야함", "부여해야 함"), ("정통집 78개", "정통집 73개")],
 7: [("신규 한식 (장안옥)", "신규 한식 (가칭 장안옥)"), ("식자제 및 제공방식 및 고객경험으로", "식자재, 제공 방식, 고객경험으로"), ("컨솁", "컨셉"),
     ("스토리텔링을 부여와 동시에 고객경험을 설계하는게", "스토리텔링을 부여하면서 고객경험을 설계하는 것이")],
 8: [],
 9: [("투자금회수(1.6년)", "시설 투자금 회수(1.6년)"), ("김치찌개 브랜드 점포 평균은 월 2,062만~2,644만원", "백채김치찌개 점포 평균은 월 3,350만원 (부가세 포함)"), ("3개월 매출BEP달성", "3개월 월 BEP 전환"), ("장안옥은 삼산회관", "장안옥(가칭)은 삼산회관"), ("확보하는걸 목표로함", "확보하는 것을 목표로 함"),
     ("월평균 1.2억~1.3억원 달성", "월평균 1.3억원 달성")],
 10: [("3개월 운영시점 운영BEP 전환", "3개월 운영 시점 월 BEP 전환"), ("50석 기준 점심 -회전, 저녁 약 -회전", "50석 기준 점심 2.4회전, 저녁 2.2회전"),
      ("교대점·말죽거리점은 사업부 확인(막대는 중간값). 일 객수는 계산, 저녁 객단가와 40석은 가정", "교대점·말죽거리점은 사업부 확인. 일 객수는 계산, 저녁 객단가와 50석은 가정"),
      ("1년 6개월 누적 BEP", "1년 6개월 시설 투자금 회수"), ("1년 6개월 시점 투자금 회수를  목표로 함", "1년 6개월 시점 시설 투자금 회수를 목표로 함"),
      ("투자금 회수 목표", "시설 투자금 회수"), ("4.5배", "3.9배"), ("점포 평균 월 2,062만~2,644만원", "백채김치찌개 점포 평균 월 3,350만원"), ("김치찌개 브랜드 점포 평균 대비", "백채김치찌개 점포 평균 대비")],
 12: [("1호점 30~40평대에서 상품과 오픈 주방 검증", "1호점 : 주거 + 핫플 복합상권 (잠실, 성수)"), ("14평 1호점 → 64개 (2025)", "14평 1호점 → 85개 (2026)"), ("5개 → 51개 (2022 → 2025)", "5개 → 70개 (2022 → 2026)")],
}
n = 0
for i, sl in enumerate(prs.slides, 1):
    for old, new in FIX.get(i, []):
        hit = False
        for par in fixlib.paragraphs(sl):
            if old in "".join(r.text for r in par.runs) and fixlib._replace_in_par(par, old, new) is not False:
                hit = True; n += 1; break
        if not hit: print("못 찾음", i, old)
# 8쪽 제목에 가칭 표기
for sh in prs.slides[7].shapes:
    if sh.has_text_frame and sh.text_frame.text == "4-1. 신규 한식 브랜드":
        for par in sh.text_frame.paragraphs:
            fixlib._replace_in_par(par, "4-1. 신규 한식 브랜드", "4-1. 신규 한식 브랜드 (가칭 장안옥)"); n += 1
        break
# 10쪽 차트 항목명
for sh in prs.slides[9].shapes:
    if getattr(sh, "has_chart", False) and sh.has_chart:
        ch = sh.chart; pl = ch.plots[0]
        cats = [c.replace("장안옥 1호점 목표", "장안옥(가칭) 1호점 목표") for c in pl.categories]
        cd = CategoryChartData(); cd.categories = cats
        for s in pl.series: cd.add_series(s.name, list(s.values))
        ch.replace_data(cd); n += 1
# 7쪽 고기 행: 노란 칸(사용자 표시)을 조사 결과로 채움. 출처는 조사/세광그린푸드_고기브랜드_조사.md
from pptx.dml.color import RGBColor
def set_cell(cell, lines, rgb):
    tf = cell.text_frame
    paras = list(tf.paragraphs)
    for k, line in enumerate(lines):
        par = paras[k] if k < len(paras) else None
        if par is None:
            par = copy.deepcopy(paras[0]._p); paras[0]._p.getparent().append(par)
            from pptx.text.text import _Paragraph
            par = _Paragraph(par, tf)
        runs = list(par.runs)
        runs[0].text = line
        for r in runs[1:]: r._r.getparent().remove(r._r)
        runs[0].font.color.rgb = rgb; runs[0].font.underline = False
    for par in paras[len(lines):]: par._p.getparent().remove(par._p)
for sh in prs.slides[6].shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        row = sh.table.rows[3]
        set_cell(row.cells[2], ["산청숯불가든", "석암생소금구이", "달맞이광장바베큐"], RGBColor(0, 0, 0))
        set_cell(row.cells[3], ["흑돼지 숯불구이, 돌주물판 소금구이, 참나무 장작 화덕 치킨"], RGBColor(0, 0, 0))
        set_cell(row.cells[4], ["세광그린푸드 7개 브랜드 150여 개점", "석암생소금구이 론칭 1년 만에 80개점"], RGBColor(0xC0, 0, 0))
        n += 3
# 11쪽 투자/시기 칸에 1호점 후보 상권 한 줄 추가. 출처는 조사/고밀주거_핫플_복합상권_조사.md
for par in list(fixlib.paragraphs(prs.slides[10])):
    if "".join(r.text for r in par.runs) == "2027년 5~6월 오픈 목표":
        newp = copy.deepcopy(par._p); par._p.addnext(newp)
        from pptx.text.text import _Paragraph
        np_ = _Paragraph(newp, None); rs = list(np_.runs); rs[0].text = "잠실 or 성수·서울숲 (복합상권)"
        for r in rs[1:]: r._r.getparent().remove(r._r)
        n += 1; break
prs.save(out); print("고친 곳", n)
