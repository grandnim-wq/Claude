# 기준 덱에 새 장을 끼운다(그림과 링크 관계까지 옮김). 사용: python3 add_pages.py <기준 pptx> <추가 pptx> <출력 pptx>
# 추가 pptx의 1번 장은 3-6 다음(11쪽), 2번 장은 맨 뒤에 둔다.
import copy, io, sys
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
base, addp, out = sys.argv[1:4]
prs = Presentation(base); add = Presentation(addp)
layout = [l for l in prs.slide_layouts if l.name == "CONTENT"][0]


def copy_slide(src):
    ns = prs.slides.add_slide(layout)
    tree = ns.shapes._spTree
    for ch in list(tree)[2:]:
        tree.remove(ch)
    cache = {}
    for ch in list(src.shapes._spTree)[2:]:
        el = copy.deepcopy(ch)
        for node in el.iter():
            for k in (RNS + "embed", RNS + "link", RNS + "id"):
                rid = node.get(k)
                if not rid:
                    continue
                if rid not in cache:
                    rel = src.part.rels[rid]
                    if rel.is_external:
                        cache[rid] = ns.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    elif rel.reltype == RT.IMAGE:
                        cache[rid] = ns.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))[1]
                    else:
                        raise RuntimeError("옮기지 못한 관계 " + rel.reltype)
                node.set(k, cache[rid])
        tree.append(el)
    return ns


n0 = len(prs.slides)
copy_slide(add.slides[0]); copy_slide(add.slides[1])
lst = prs.slides._sldIdLst; ids = list(lst)
order = ids[:10] + [ids[n0]] + ids[10:n0] + [ids[n0 + 1]]
for e in ids: lst.remove(e)
for e in order: lst.append(e)
prs.save(out)
print("saved", len(prs.slides))
