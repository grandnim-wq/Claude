# 사용자 수정본(pptx)을 직접 고치는 도구: 문단 안 런 서식을 살린 채 글자만 치환
from pptx import Presentation


def _frames(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from _frames(sh.shapes)
            continue
        if sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for r in sh.table.rows:
                for c in r.cells:
                    yield c.text_frame


def paragraphs(slide):
    for tf in _frames(slide.shapes):
        for p in tf.paragraphs:
            yield p


def _replace_in_par(p, old, new):
    runs = list(p.runs)
    text = "".join(r.text for r in runs)
    i = text.find(old)
    if i < 0:
        return False
    j = i + len(old)
    pos = 0
    first = True
    for r in runs:
        a, b = pos, pos + len(r.text)
        pos = b
        if b <= i or a >= j:
            continue
        s = max(i, a) - a
        e = min(j, b) - a
        t = r.text
        if first:
            r.text = t[:s] + new + t[e:]
            first = False
        else:
            r.text = t[:s] + t[e:]
    return True


def rep(prs, slide_no, old, new, count=1, log=None):
    """slide_no 쪽에서 old를 new로 바꾼다. count는 기대 건수(None이면 있는 만큼)."""
    slide = prs.slides[slide_no - 1]
    n = 0
    for p in paragraphs(slide):
        while _replace_in_par(p, old, new):
            n += 1
            if new and old in new:
                break
    if count is not None and n != count:
        raise AssertionError(f"{slide_no}쪽 '{old[:30]}' 기대 {count}건, 실제 {n}건")
    if log is not None:
        log.append((slide_no, old, new, n))
    return n


def find(prs, key):
    out = []
    for si, s in enumerate(prs.slides, 1):
        for p in paragraphs(s):
            t = "".join(r.text for r in p.runs)
            if key in t:
                out.append((si, t))
    return out
