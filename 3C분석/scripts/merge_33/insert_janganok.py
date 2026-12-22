# 장안옥 장(차별화와 성공 근거, 성공 근거 도표)을 통합본 최종의 '4-1. 신규 한식 브랜드' 뒤에 순서대로 끼운다(이미 있으면 바꿔 끼움).
# 사용: python3 insert_janganok.py <통합본 최종 pptx> <새 장 pptx> <출력 pptx> [앞 장 제목, 기본 '4-1. 신규 한식 브랜드']
import sys
from pptx import Presentation
from pptx.util import Emu
from mergelib import copy_slide, title_shape, fill_slide
base, add_p, out = sys.argv[1:4]
prs = Presentation(base); add = Presentation(add_p)
tt = lambda sl: title_shape(sl).text_frame.text if title_shape(sl) is not None else ""
after = sys.argv[4] if len(sys.argv) > 4 else "4-1. 신규 한식 브랜드"
lst = prs.slides._sldIdLst
for src in add.slides:
    T = tt(src)
    exist = [sl for sl in prs.slides if tt(sl) == T]
    if exist:
        ns = fill_slide(prs, exist[0], src)
    else:
        layout = [l for l in prs.slide_layouts if l.name == "CONTENT"][0]
        ns = copy_slide(prs, src, layout)
        ids = list(lst); new = ids[-1]; rest = ids[:-1]
        pos = [i for i, sl in enumerate(list(prs.slides)[:-1]) if tt(sl) == after][0]
        order = rest[:pos + 1] + [new] + rest[pos + 1:]
        for e in ids: lst.remove(e)
        for e in order: lst.append(e)
    for sh in ns.shapes:
        if sh.name == "headline":
            sh.top = Emu(738168)
    after = T
prs.save(out); print("saved", len(prs.slides))
