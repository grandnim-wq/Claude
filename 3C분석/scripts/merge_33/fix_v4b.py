# v4 추가 수정(2026-12-21 사용자 답): 양식 플래그십 면적 '1층 30평 / 2층 50평', 12쪽 신규 2개 난이도 기호를 중간(◐)으로
# 사용: python3 fix_v4b.py <pptx> (제자리 수정)
import sys
from pptx import Presentation
from fixlib import rep, _replace_in_par
f = sys.argv[1]; prs = Presentation(f)
rep(prs, 6, "파일럿샵 5억, 30~40평대", "투자 5억, 1층 30평 / 2층 50평")
n = 0
for sh in prs.slides[11].shapes:
    if getattr(sh, "has_table", False) and sh.has_table:
        t = sh.table
        head = [c.text_frame.text.strip() for c in t.rows[0].cells]
        col = head.index("난이도")
        for row in list(t.rows)[1:]:
            name = row.cells[0].text_frame.text
            if "신규 한식" in name or "신규 양식" in name:
                for p in row.cells[col].text_frame.paragraphs:
                    if _replace_in_par(p, "●", "◐"): n += 1
assert n == 2, n
prs.save(f); print("ok", n)
