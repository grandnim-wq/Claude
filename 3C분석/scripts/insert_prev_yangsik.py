"""2차 보고 덱의 '3-4. 신규 양식 : 브랜드 콘셉트' 앞에 1차 보고(통합본 최종)의 '4-2. 신규 양식 브랜드' 장을 끼운다(2026-12-24 사용자 지시).
build_meeting2_deck.js로 덱을 만든 뒤 매번 실행: python3 scripts/insert_prev_yangsik.py <2차 보고 pptx>"""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "merge_33"))
from pptx import Presentation
from mergelib import copy_slide, title_shape
out = sys.argv[1]
SRC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "20261221", "33_퓨처랩_사업방향_통합본_최종.pptx")
T_SRC, T_NEW, BEFORE = "4-2. 신규 양식 브랜드", "3-3. 신규 양식 : 1차 보고 내용", "3-4. 신규 양식"
REPL = {"2027년 하반기 오픈 목표": "2027년 6~7월 오픈 목표"}   # 12-24 사용자 지시: 양식 오픈은 6~7월
prs = Presentation(out); src = Presentation(SRC)
assert abs(prs.slide_width - src.slide_width) < 1000, "슬라이드 크기가 다름"
def ttl(sl):
    t = title_shape(sl); return t.text_frame.text if t is not None else ""
if any(ttl(sl) == T_NEW for sl in prs.slides): sys.exit("이미 끼워져 있음")
ssl = [sl for sl in src.slides if ttl(sl) == T_SRC][0]
layout = [l for l in prs.slide_layouts if l.name == "CONTENT"][0]
ns = copy_slide(prs, ssl, layout)
REPL[T_SRC] = T_NEW
for sh in ns.shapes:
    if not sh.has_text_frame: continue
    for para in sh.text_frame.paragraphs:
        runs = para.runs; full = "".join(r.text for r in runs)   # 사용자가 고친 글은 런이 잘게 나뉘어 있어 문단 단위로 바꿈
        for a, b in REPL.items():
            if (a == T_SRC and full.strip() == a) or (a != T_SRC and a in full):
                runs[0].text = full.replace(a, b)
                for r in runs[1:]: r.text = ""
                full = runs[0].text
lst = prs.slides._sldIdLst; ids = list(lst); new = ids[-1]; rest = ids[:-1]
pos = [i for i, sl in enumerate(list(prs.slides)[:-1]) if ttl(sl).startswith(BEFORE)][0]
for e in ids: lst.remove(e)
for e in rest[:pos] + [new] + rest[pos:]: lst.append(e)
prs.save(out); print("끼움:", pos + 1, "쪽 /", len(prs.slides), "쪽")
