"""2차 보고 덱의 한식 장 끝('3. 신규 양식' 앞)에 막국수 세션의 2호 후보 2쪽을 끼운다(2026-12-25 사용자 지시).
build_meeting2_deck.js → insert_prev_yangsik.py 뒤에 실행: python3 scripts/insert_makguksu.py <2차 보고 pptx>"""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "merge_33"))
from pptx import Presentation
from mergelib import copy_slide, title_shape
out = sys.argv[1]
SRC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "20261224", "막국수", "02_막국수_수육_한식후보.pptx")
TITLES = {"1. 한식 2호 후보: 막국수·수육": "2-6. 신규 한식 : 2호 후보 막국수·수육",
          "1. 막국수·수육: 타깃 매장 2곳": "2-6. 신규 한식 : 막국수·수육 타깃 매장 2곳",
          "2. 막국수·수육: 김치요리와 비교": "2-7. 신규 한식 : 막국수·수육과 김치요리 비교"}
BEFORE = "3. 신규 양식"
prs = Presentation(out); src = Presentation(SRC)
assert abs(prs.slide_width - src.slide_width) < 1000, "슬라이드 크기가 다름"
def ttl(sl):
    t = title_shape(sl); return t.text_frame.text.strip() if t is not None else ""
if any(ttl(sl) in TITLES.values() for sl in prs.slides): sys.exit("이미 끼워져 있음")
layout = [l for l in prs.slide_layouts if l.name == "CONTENT"][0]
n0 = len(prs.slides); added = 0
for ssl in src.slides:
    old = ttl(ssl); assert old in TITLES, "막국수 덱 제목이 바뀜: " + old
    ns = copy_slide(prs, ssl, layout); added += 1
    t = title_shape(ns); runs = t.text_frame.paragraphs[0].runs
    runs[0].text = TITLES[old]
    for r in runs[1:]: r.text = ""
lst = prs.slides._sldIdLst; ids = list(lst); new = ids[-added:]; rest = ids[:-added]
pos = [i for i, sl in enumerate(list(prs.slides)[:n0]) if ttl(sl).startswith(BEFORE)][0]
for e in ids: lst.remove(e)
for e in rest[:pos] + new + rest[pos:]: lst.append(e)
prs.save(out); print("끼움:", pos + 1, "~", pos + added, "쪽 /", len(prs.slides), "쪽")
