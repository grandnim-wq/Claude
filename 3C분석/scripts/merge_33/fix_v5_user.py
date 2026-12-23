# 사용자 수정본 V5(2026-12-23, 청와옥 추가와 특수기호 수정)를 기준 파일로 삼아 직접 고친다.
# 1) 6~7쪽 청와옥 정보 보강 2) 발표 대본에서 말하는 핵심 글자에 밑줄. 노트는 add_notes.py로 따로 넣는다.
# 사용: python3 fix_v5_user.py <입력 pptx> <출력 pptx>
import sys, copy
from pptx import Presentation
from pptx.text.text import _Paragraph
import fixlib
src, out = sys.argv[1:3]
prs = Presentation(src)

def underline(par, sub):
    """문단 안에서 sub에 해당하는 글자만 밑줄. 런 경계에 걸리면 런을 쪼갠다."""
    runs = list(par.runs); text = "".join(r.text for r in runs)
    i = text.find(sub)
    if i < 0: return False
    j = i + len(sub); pos = 0
    for r in runs:
        a, b = pos, pos + len(r.text); pos = b
        if b <= i or a >= j: continue
        s, e = max(i, a) - a, min(j, b) - a
        t = r.text
        pieces = [(t[:s], False), (t[s:e], True), (t[e:], False)]
        pieces = [(x, u) for x, u in pieces if x]
        base = r._r; first = True; clean = copy.deepcopy(base)  # 밑줄을 넣기 전 원본 서식
        for x, u in pieces:
            el = base if first else copy.deepcopy(clean)
            if not first: prev.addnext(el)
            run = [k for k in _Paragraph(par._p, None).runs if k._r is el][0]
            run.text = x
            if u: run.font.underline = True
            prev = el; first = False
    return True

def set_cell_lines(cell, lines):
    tf = cell.text_frame; paras = list(tf.paragraphs)
    for k, line in enumerate(lines):
        if k < len(paras): par = paras[k]
        else:
            el = copy.deepcopy(paras[0]._p); paras[-1]._p.addnext(el) if k == len(paras) else last.addnext(el)
            par = _Paragraph(el, tf)
        last = par._p
        rs = list(par.runs); rs[0].text = line
        for r in rs[1:]: r._r.getparent().remove(r._r)

n = 0
# ---------- 1) 청와옥 보강 (출처: 조사/청와옥_조사.md) ----------
for par in fixlib.paragraphs(prs.slides[5]):
    if "".join(r.text for r in par.runs) == "매출 352억, 영업이익 127억 (2025)":
        fixlib._replace_in_par(par, "매출 352억, 영업이익 127억 (2025)", "명동교자 매출 352억, 청와옥 직영 9곳"); n += 1
for sh in prs.slides[6].shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        row = sh.table.rows[1]
        assert "청와옥" in row.cells[2].text
        set_cell_lines(row.cells[3], ["프리미엄 칼국수와 만두(단일 메뉴)", "편백찜 정식과 유기 식기로 내는 순대국"])
        set_cell_lines(row.cells[4], ["명동교자 직영 4곳, 매출 352억 (2025)", "청와옥 1호점(2019) → 직영 9곳 (2026)"])
        n += 2
# ---------- 2) 밑줄 (발표 대본에서 굵게 말하는 숫자와 핵심 문구) ----------
UL = {
 2: ["자사를 대표하는 랜드마크 브랜드가 필요"],
 3: ["투자 각 5억", "3개월 월 BEP 전환 / 월매출 1.2억"],
 5: ["17평 월매출 1.3억", "2층 20평 월매출 2.2억"],
 6: ["명동교자 매출 352억, 청와옥 직영 9곳", "본점매각, 관리미흡, 마케팅부재", "주관부서에서 직영본점 운영"],
 7: ["식자재, 제공 방식, 고객경험으로 특별함을 부여"],
 8: ["월매출 1.3억", "1호점 : 5억, 30평대", "2027년 4월 오픈 목표"],
 9: ["점심 찌개 한 상 + 저녁 철판 김치구이 + 솥밥", "월평균 1.3억원 달성", "하루 약 230명"],
 10: ["3.9배", "월 BEP 전환", "시설 투자금 회수", "하루 230명"],
 11: ["파일럿샵 5억, 30~40평대", "2027년 5~6월 오픈 목표", "잠실 or 성수·서울숲"],
 12: ["주문 뒤 4분", "가족 외식 수요, 고밀 주거상권 출점", "2인 테이블 단가 약 35,000원"],
 13: ["리브랜딩 또는 브랜드 교체"],
 14: ["일본식 카레를 접목하여 구매주기 확보", "2027년 준비, 전개 시점 추후 결정"],
 15: ["주문 즉시 바로 담아 주는 패스트캐주얼", "백화점 MD요청시점 전환"],
 16: ["가맹점 운영으로 운영 노하우 습득", "2.5억 예상"],
 18: ["신규 브랜드 2개를 런칭"],
 19: ["1~2월 : 메뉴 개발자 2명", "상반기 : 신규 브랜드 2개 런칭"],
 22: ["1안: 자체 브랜드 2개 신규 런칭", "메뉴 개발 2명(1~2월), 직영팀장·주방실장 (2~3월), 마케터 1명(3월)", "2027년 사업 착수 범위, 본사 인력 5명 순차적 채용 여부"],
}
for i, subs in UL.items():
    for sub in subs:
        hit = 0
        for par in list(fixlib.paragraphs(prs.slides[i - 1])):
            if sub in "".join(r.text for r in par.runs) and underline(par, sub): hit += 1
        if not hit: print("못 찾음", i, sub)
        n += hit
prs.save(out); print("고친 곳", n)
