# 발표 대본(43_1차보고_발표대본.md)의 쪽별 대본을 통합본 슬라이드 노트에 넣는다. 본문 도형은 건드리지 않는다.
# 사용: python3 add_notes.py <입력 pptx> <대본 md> <출력 pptx>
import re, sys
from pptx import Presentation
from pptx.oxml import parse_xml
BODY_XML = ('<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p:nvSpPr><p:cNvPr id="%d" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>')
src, md, out = sys.argv[1:4]
text = open(md, encoding="utf-8").read()
body = text.split("## 쪽별 대본", 1)[1].split("\n## ", 1)[0]
notes = {}
for m in re.finditer(r"### ([\d~]+)쪽\. (.+?)\n(.*?)(?=\n### |\Z)", body, re.S):
    rng, head, lines = m.group(1), m.group(2).strip(), m.group(3).strip().replace("**", "")
    nums = [int(x) for x in rng.split("~")]
    first, last = nums[0], nums[-1]
    notes[first] = "[" + head + "]\n" + lines
    for k in range(first + 1, last + 1):
        tail = [l for l in lines.split("\n") if l.startswith(str(k) + "쪽")] or [lines.split("\n")[-1]]
        notes[k] = "[" + head + " (앞 장에 이어서)]\n" + "\n".join(tail)
prs = Presentation(src)
if len(prs.slides) != max(notes):
    print("주의: 슬라이드", len(prs.slides), "쪽, 대본", max(notes), "쪽")
n = 0
for i, sl in enumerate(prs.slides, 1):
    if i in notes:
        ns = sl.notes_slide
        tf = ns.notes_text_frame
        if tf is None:  # 노트 본문 자리가 지워진 장은 본문 자리(placeholder)를 다시 만든다
            sp = parse_xml(BODY_XML % (len(ns.shapes._spTree) + 1))
            ns.shapes._spTree.append(sp)
            tf = ns.notes_text_frame
        tf.text = notes[i]; n += 1
prs.save(out); print("노트 넣은 장", n)
