# 사용자가 영상 자료 장을 4쪽으로 옮긴 최종본에 맞춰 정리(2026-12-21)
# 1) 제목 번호를 새 순서에 맞게 다시 매김  2) 헤드라인 위치를 한 값으로 통일
# 3) 영상 장: 검은 카드 전체와 재생 버튼에도 링크  4) 6쪽 헤드라인 문장 정리
# 사용: python3 fix_final2.py <입력 pptx> <출력 pptx>
import re, sys, copy
from pptx import Presentation
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from fixlib import rep, _replace_in_par

src, dst = sys.argv[1:3]
prs = Presentation(src)
HEAD_TOP = 738168


def title_shape(s):
    for sh in s.shapes:
        if sh.is_placeholder and "TITLE" in str(sh.placeholder_format.type):
            return sh


# 1) 제목 번호
for i, s in enumerate(prs.slides, 1):
    ts = title_shape(s)
    if ts is None:
        continue
    old = ts.text_frame.text
    if old.startswith("참고. "):
        new = "3. " + old[len("참고. "):]
    else:
        m = re.match(r"^(\d+)((?:-\d+)?)\. ", old)
        n = int(m.group(1))
        new = (f"{n + 1}{m.group(2)}. " + old[m.end():]) if n >= 3 else old
    if new != old:
        p = ts.text_frame.paragraphs[0]
        k = len(old) - len(old.lstrip())
        head_old = old[: old.index(". ") + 2]; head_new = new[: new.index(". ") + 2]
        assert _replace_in_par(p, head_old, head_new), old
        print(i, old, "→", ts.text_frame.text)

# 2) 헤드라인 위치
for i, s in enumerate(prs.slides, 1):
    for sh in s.shapes:
        if sh.name == "headline" and sh.top != HEAD_TOP:
            print(i, "headline", sh.top, "→", HEAD_TOP); sh.top = Emu(HEAD_TOP)

# 3) 영상 장
vs = [s for s in prs.slides if "브랜드별 영상 자료" in (title_shape(s).text_frame.text if title_shape(s) is not None else "")][0]
pics = [sh for sh in vs.shapes if sh.shape_type == 13 and sh.click_action.hyperlink.address]
cards = []
for sh in vs.shapes:
    if sh.shape_type == 1 and sh.fill.type == 1 and str(sh.fill.fore_color.rgb) == "1A1A1A":
        cards.append(sh)
n_card = n_play = 0
for pic in pics:
    url = pic.click_action.hyperlink.address
    cx, cy = pic.left + pic.width // 2, pic.top + pic.height // 2
    for c in cards:
        if c.left <= cx <= c.left + c.width and c.top <= cy <= c.top + c.height:
            c.click_action.hyperlink.address = url; n_card += 1
    d = Emu(300000)  # 재생 버튼 지름 약 0.33인치
    circ = vs.shapes.add_shape(MSO_SHAPE.OVAL, cx - d // 2, cy - d // 2, d, d)
    circ.fill.solid(); circ.fill.fore_color.rgb = RGBColor(0, 0, 0)
    clr = circ.fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
    a = clr.makeelement(qn("a:alpha"), {"val": "55000"}); clr.append(a)
    circ.line.color.rgb = RGBColor(255, 255, 255); circ.line.width = Emu(9525)
    circ.name = "play"; circ.click_action.hyperlink.address = url
    t = Emu(120000)
    tri = vs.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, cx - t // 2 + Emu(12000), cy - t // 2, t, t)
    tri.rotation = 90; tri.fill.solid(); tri.fill.fore_color.rgb = RGBColor(255, 255, 255); tri.line.fill.background()
    tri.name = "play"; tri.click_action.hyperlink.address = url
    n_play += 1
print("cards linked", n_card, "play buttons", n_play)

# 4) 6쪽 헤드라인 문장
rep(prs, 6, "한국인의 소울푸드 김치 요리는 구매 주기가 짧으며 선호도가 높은, 삼산회관을 기획한 핵심 노하우를 살려 자체 한식 브랜드 우선기획 및 런칭하고자 함",
    "한국인의 소울푸드인 김치 요리는 구매 주기가 짧고 선호도가 높으므로, 삼산회관을 기획한 핵심 노하우를 살려 자체 한식 브랜드를 우선 기획 및 런칭하고자 함")
prs.save(dst)
