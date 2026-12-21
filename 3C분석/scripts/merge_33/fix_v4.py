# v4(17쪽)에 '하반기 3개는 2027년 사업 준비, 전개 시점은 회사 방향성에 따라 결정'(2026-12-21 사용자 확정)을 반영
# 사용: python3 fix_v4.py <pptx> (제자리 수정)
import sys
from pptx import Presentation
from fixlib import rep
f = sys.argv[1]
prs = Presentation(f); log = []
def R(n, a, b, count=1): rep(prs, n, a, b, count=count, log=log)
R(8, "2027년 하반기 기획 및 오픈", "2027년 준비, 전개 시점 추후 결정")
R(10, "베트남 브랜드 / 27년 하반기", "베트남 브랜드 / 2027년 준비")
R(12, "● 유리   ◐ 보통   ○ 불리   (본사 인력 부담은 낮을수록 ●)",
  "● 유리   ◐ 보통   ○ 불리   (본사 인력 부담은 낮을수록 ●)   /   ③~⑤는 2027년 준비, 투자는 전개 시점 확정 뒤 집행")
R(13, "백화점 매장 오픈세팅", "오픈 준비 (시점 추후 결정)")
R(13, "기존 매장 순차적 리뉴얼", "리뉴얼 준비 (MD 요청 시 전환)")
R(13, "가맹점 오픈 및 운영", "가맹 준비 (시점 추후 결정)")
R(13, "하반기 : 리뉴얼 2개 / 가맹점 1개", "하반기 : 리뉴얼, 가맹점 운영 준비")
R(16, "후보 브랜드 1~2곳과 첫 가맹점 매장오픈", "후보 브랜드 1~2곳 선정, 전개 시점은 회사 방향에 따라 결정")
R(16, "나머지 3개는 협의", "나머지 3개는 2027년 준비, 전개 시점은 회사 방향에 따라 결정")
# 12쪽 표 ③ 퓨전 양식 행의 오픈 가능 시기
done = 0
for sh in prs.slides[11].shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            if "퓨전" in row.cells[0].text_frame.text:
                from fixlib import _replace_in_par
                for p in row.cells[2].text_frame.paragraphs:
                    if _replace_in_par(p, "2027년 하반기", "시점 추후 결정"): done += 1
assert done == 1, done
log.append((12, "③ 오픈 가능 시기 2027년 하반기", "시점 추후 결정", 1))
prs.save(f)
for l in log: print(l)
