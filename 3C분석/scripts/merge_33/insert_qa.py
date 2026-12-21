# 예상 질문과 답 장을 통합본 최종의 '4. 5WAY 선정 이유' 바로 뒤에 끼운다(이미 있으면 바꿔 끼움).
# 사용: python3 insert_qa.py <통합본 최종 pptx> <예상 질문 장 pptx> <출력 pptx>
import sys
from pptx import Presentation
from pptx.util import Emu
from mergelib import copy_slide, title_shape
base, qa, out = sys.argv[1:4]
prs = Presentation(base); add = Presentation(qa)
T = "4. 5WAY 선정 이유: 예상 질문과 답"
lst = prs.slides._sldIdLst
for sl, e in list(zip(list(prs.slides), list(lst))):
    ts = title_shape(sl)
    if ts is not None and ts.text_frame.text == T:
        prs.part.drop_rel(e.rId); lst.remove(e)
layout = [l for l in prs.slide_layouts if l.name == "CONTENT"][0]
ns = copy_slide(prs, add.slides[0], layout)
for sh in ns.shapes:
    if sh.name == "headline":
        sh.top = Emu(738168)
ids = list(lst); new = ids[-1]; rest = ids[:-1]
pos = [i for i, sl in enumerate(list(prs.slides)[:-1]) if title_shape(sl) is not None and title_shape(sl).text_frame.text == "4. 5WAY 선정 이유"][0]
order = rest[:pos + 1] + [new] + rest[pos + 1:]
for e in ids: lst.remove(e)
for e in order: lst.append(e)
prs.save(out); print("saved", len(prs.slides))
