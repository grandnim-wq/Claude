import copy, sys
from pptx import Presentation
from pptx.util import Pt
SP="/tmp/claude-0/-home-user-Claude/0db7efae-5a28-5bcc-85cf-397eef48ef48/scratchpad/up32/"
OUT="/home/user/Claude/3C분석/20261221/33_퓨처랩_사업방향_통합본.pptx"
prs=Presentation(SP+"user.pptx"); add=Presentation(SP+"add3.pptx")
log=[]
def paras(slide):
    def walk(shapes):
        for sh in shapes:
            if sh.shape_type==6:  # group
                yield from walk(sh.shapes)
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs: yield p
            if getattr(sh,"has_table",False) and sh.has_table:
                for r in sh.table.rows:
                    for c in r.cells:
                        for p in c.text_frame.paragraphs: yield p
    yield from walk(slide.shapes)
def rep(slide, old, new, sno):
    n=0
    for p in paras(slide):
        full="".join(r.text for r in p.runs)
        if old not in full: continue
        done=False
        for r in p.runs:
            if old in r.text:
                r.text=r.text.replace(old,new); done=True
        if not done:
            runs=p.runs; runs[0].text=full.replace(old,new)
            for r in runs[1:]: r.text=""
        n+=1
    if n: log.append((sno,old,new,n))
    return n
slides=list(prs.slides)
# 1) 쪽별 수정 (사용자 파일 쪽 번호 기준)
per={7:[("3-3. 전면리뉴얼: 퓨전양식","3-4. 전면 리뉴얼: 퓨전양식"),("3. 오므토토마토 브랜드 리뉴얼 검토","3. 이름만 남기거나 이름도 바꾸는 전면 리브랜딩"),("오므토 해리티지를 계승할경우","오므토 이름만 남길지, 이름도 바꿀지"),("스토리텔링을 어떻게 입힐것인지","새 브랜드의 스토리텔링 방향")],
     8:[("3-4. 전면 리뉴얼: 패스트캐주얼","3-5. 전면 리뉴얼: 패스트캐주얼")],
     9:[("3-5. 메가 프랜차이즈","3-6. 메가 프랜차이즈")],
     11:[("6. 2027년 일정","5. 2027년 일정")],
     4:[("오므토토마토 브랜드이미지 중","이름(오므토)만 남기거나"),("상호명의 일부만 편입사용","이름도 교체 검토")]}
for sno,lst in per.items():
    for a,b in lst:
        if not rep(slides[sno-1],a,b,sno): print("MISS",sno,a)
# 2) 오탈자
typos=[("컨센션","컨세션"),("니즈애","니즈에"),("밀리언스","밀리언즈"),("목표로함","목표로 함"),("트랜드","트렌드"),("구매주기 보안","구매주기 보완"),("해리티지","헤리티지"),("구축하고자함","구축하고자 함"),("시작되어야함","시작되어야 함"),("포장해논","포장해 놓은"),("주문즉시","주문 즉시"),("가맹계약후","가맹계약 후"),("출점시","출점 시")]
for i,sl in enumerate(slides,1):
    for a,b in typos: rep(sl,a,b,i)
# 3) 새 장 3개 추가
layout=[l for l in prs.slide_layouts if l.name=="CONTENT"][0]
new=[]
for k in (1,2,3):
    src=add.slides[k]; ns=prs.slides.add_slide(layout)
    tree=ns.shapes._spTree
    for ch in list(tree)[2:]: tree.remove(ch)
    for ch in list(src.shapes._spTree)[2:]: tree.append(copy.deepcopy(ch))
    try:
        if src.has_notes_slide and ns.notes_slide.notes_text_frame is not None:
            ns.notes_slide.notes_text_frame.text=src.notes_slide.notes_text_frame.text
    except Exception as e: print("notes skipped", k, e)
    new.append(ns)
# 4) 순서: 1~6, 리뉴얼 수준, 7~11, 조직 2장, 12
lst=prs.slides._sldIdLst; ids=list(lst)
order=ids[0:6]+[ids[12]]+ids[6:11]+[ids[13],ids[14]]+[ids[11]]
for e in ids: lst.remove(e)
for e in order: lst.append(e)
prs.save(OUT)
for l in log: print(l)
print("saved", len(prs.slides))
