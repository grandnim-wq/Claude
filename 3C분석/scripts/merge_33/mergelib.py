# 다른 덱의 장을 기준 덱 뒤에 옮겨 붙이는 도구: 그림, 링크, 차트(내장 엑셀 포함) 관계까지 복사
import copy, io
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.parts.chart import ChartPart

RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _copy_chart(pkg, src_chart):
    partname = pkg.next_partname("/ppt/charts/chart%d.xml")
    new = ChartPart.load(partname, src_chart.content_type, pkg, src_chart.blob)
    remap = {}
    for rid, rel in src_chart.rels.items():
        if rel.is_external:
            remap[rid] = new.relate_to(rel.target_ref, rel.reltype, is_external=True)
            continue
        tp = rel.target_part
        ext = str(tp.partname).rsplit(".", 1)[-1]
        base = str(tp.partname).rsplit("/", 1)[0]
        stem = "".join(ch for ch in str(tp.partname).rsplit("/", 1)[1].rsplit(".", 1)[0] if not ch.isdigit())
        np_ = Part(pkg.next_partname(f"{base}/{stem}%d.{ext}"), tp.content_type, pkg, tp.blob)
        remap[rid] = new.relate_to(np_, rel.reltype)
    for node in new._element.iter():
        for k in (RNS + "id", RNS + "embed", RNS + "link"):
            v = node.get(k)
            if v in remap and remap[v] != v:
                node.set(k, remap[v])
    return new


def copy_slide(prs, src, layout):
    return fill_slide(prs, prs.slides.add_slide(layout), src)


def fill_slide(prs, ns, src):
    """ns 장의 도형을 모두 지우고 src 장의 도형으로 채운다(이미 있는 장을 바꿔 끼울 때도 씀)."""
    tree = ns.shapes._spTree
    for ch in list(tree)[2:]:
        tree.remove(ch)
    cache = {}
    pkg = prs.part.package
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
                    elif rel.reltype == RT.CHART:
                        cache[rid] = ns.part.relate_to(_copy_chart(pkg, rel.target_part), RT.CHART)
                    else:
                        raise RuntimeError("옮기지 못한 관계 " + rel.reltype)
                node.set(k, cache[rid])
        tree.append(el)
    return ns


def title_shape(s):
    for sh in s.shapes:
        if sh.is_placeholder and "TITLE" in str(sh.placeholder_format.type):
            return sh
