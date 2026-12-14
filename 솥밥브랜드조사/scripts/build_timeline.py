import html, sys
out_dir = sys.argv[1]
# lanes: T=트렌드·수요, S=1인 솥밥 전문점, B=솥밥 반상·대기업, H=가정간편식·인접 업종
phases = [
 ("도입기", "2016~2020", "원조 가맹 브랜드 등장. 솥밥은 일부 한식당과 소수 가맹 브랜드의 메뉴 단계", "#E8EEF7", [
   ("2016", "B", "본우리반상 직영점으로 출발(반상 브랜드. 솥밥 반상은 2023-11 출시)", "원문"),
   ("2017-06", "S", "행복가마솥밥(채선당) 가맹사업 개시. 가마솥밥 한상", "원문 2차"),
   ("2019-08", "S", "담솥 가맹사업 개시. 가지솥밥이 시그니처", "원문 2차"),
 ]),
 ("성장기", "2021~2024", "1인 솥밥 가맹 확대로 핫플 메뉴에 안착. 가정간편식 출시가 뒤따름", "#E6F2EA", [
   ("2021-05", "H", "CJ제일제당 햇반 솥반 출시", "원문"),
   ("2021-08", "S", "솔솥 가맹사업 개시", "원문 2차"),
   ("2022", "S", "솔솥 전체 매장 41개. 담솥 본점 오픈 5개월 만에 월매출 1억원(2022-01~05)", "원문"),
   ("2022", "B", "본우리반상 가맹 시작", "원문"),
   ("2022-06", "T", "GQ 「핫플 시그널이 된 전국의 솥밥 맛집 8」. 성수, 행궁동, 대전으로 확산", "원문"),
   ("2023-01", "H", "햇반 솥반 누적 1,000만 개", "원문"),
   ("2023-02", "T", "「빵에서 다시 밥으로」 기사. 가지, 우엉, 송이 솥밥이 인기 메뉴", "원문"),
   ("2023", "S", "솔솥 전체 매장 59개. 동양솥밥 론칭(솥밥 20종, 15평)", "원문"),
   ("2023-11", "B", "본우리반상 솥밥 반상 6종 출시", "원문"),
   ("2024-02", "B", "본우리반상 그릇 단가 전달 대비 7.6% 상승(2024년 1월 대비 2월)", "원문"),
   ("2024-04", "S", "담솥 베이징 왕징에 첫 해외 매장(2024-04 무렵)", "원문"),
   ("2024", "S", "동양솥밥 가맹 시작", "원문"),
   ("2024-10", "S", "솔솥 가맹점 수 72개(창업 정보 사이트, 기준 연도 미표기)", "원문"),
   ("2024 실적", "S", "솔솥 가맹 63개(신규 19, 종료·해지 7), 순증가율 +23.5%, 폐점률 13.7%, 평균매출 6억 6,810만원. 신규 개점 29(2022) → 17(2023) → 19(2024)", "원문 2차, 2025 정보공개서"),
   ("2024 실적", "B", "본우리반상 가맹 16개, 폐점률 28.6%", "원문 2차"),
 ]),
 ("성숙기 초입(추정)", "2025~2026", "새 솥밥 브랜드는 대기업 직영으로 출시, 1인 솥밥 가맹은 해외와 업종전환으로 확장. 2025년 가맹점 순증은 지속", "#FBF1E1", [
   ("2025-01", "S", "담솥 국내 50개 이상 보도", "원문"),
   ("2025-02", "H", "햇반 솥반 누적 3,000만 개(2024년 매출 전년 대비 27% 증가)", "원문"),
   ("2025-04", "B", "CJ푸드빌 누룩 오픈(을지로). 낮 솥밥 반상, 밤 안주와 전통주", "원문"),
   ("2025-05", "S", "솔솥 태국 방콕 센트럴월드 1호점(2025-05-30)", "원문"),
   ("2025-06", "B", "아워홈 손수헌 인천공항 T1 입점(156석). 병원, 실버타운에서 운영하던 기존 브랜드", "원문"),
   ("2025-07", "B", "본우리반상 고대안암병원점(가맹) 월매출 2억원 돌파", "원문"),
   ("2025-09", "S", "동양솥밥 대만 1호점(2025-09~10)", "원문"),
   ("2025 실적", "S", "가맹점 순증가율 담솥 +18.9%(가맹 44, 폐점률 13.5%), 동양솥밥 +30%(가맹 13, 폐점률 10%), 솥밥예찬 0%(폐점률 25%). 담솥 평균매출 8억 4,300만원(2023) → 5억 7,000만원(2025)", "원문 2차"),
   ("2025 실적", "B", "본우리반상 가맹 26개, 순증가율 +62.5%, 폐점률 6.3%", "원문 2차"),
   ("2026-01", "H", "죽이야기(가맹 400여 개) 솥죽, 솥밥, 덮밥, 비빔밥 등 한식 전반으로 메뉴 확장", "원문"),
   ("2026-01", "S", "동양솥밥 여의도점, 국내 17호점", "검색요약, 확인 필요"),
   ("2026-02", "B", "본우리반상 연세암병원점, 병원 상권 10호점", "원문"),
   ("2026-07", "S", "담솥 국내 49개(가맹 47 중 11개가 업종전환). 덮밥, 규동 매장 전환 시 솥밥 머신 무상. 태국 마스터 프랜차이즈 계약 보도(계약일 확인 필요)", "원문"),
   ("2026-07", "H", "동원F&B 냉동 솥밥 3종 기사", "원문"),
   ("2026-08", "B", "본우리반상 31개점(특수상권 25). 2026년 말 50호점 목표", "원문"),
   ("2026-08", "S", "동양솥밥 21호점까지 확대(대만 4 포함, 기사 기준)", "원문"),
   ("2026-09", "S", "담솥 국내 약 60개 보도, 태국 11월 개점 준비", "원문"),
   ("2026-09", "H", "현대그린푸드 가매일식(현대백화점 판교). 일식 메뉴 약 40종 중 볼락구이솥밥", "원문"),
   ("2026-10", "B", "풀무원푸드앤컬처 찬장(스타필드 운정). 프리미엄 솥밥 전문점", "원문"),
   ("2026-10", "T", "본우리반상 오픈업 추정 매출: 고대안암 월 1.6억~1.9억, 그 밖의 매장 월 700만~4,000만원", "사용자제공, 오픈업 추정"),
   ("2026-10~11", "B", "본우리반상 경북대병원, 유성터미널에서 복수 브랜드 컨세션 병행", "원문, 2026-11-24 조사"),
   ("2026-11", "B", "롯데GRS 열두달화덕(롯데백화점 강남). 화덕 생선구이와 솥밥", "원문"),
   ("2026-11", "S", "동양솥밥 공식 목록 국내 25, 대만 4", "원문, 2026-11-24 조사"),
   ("2026-12", "S", "솔솥 공식 목록 국내 64개(직영 포함, 운영 63). 해외 태국 11, 홍콩 2 등", "원문, 2026-12-07 열람"),
 ]),
]
lanes = [("T","트렌드, 수요"),("S","1인 솥밥 전문점(가맹)"),("B","솥밥 반상, 대기업 컨세션"),("H","가정간편식, 인접 업종")]

# ---------- markdown ----------
md = []
md.append("# **국내 솥밥 트렌드와 사업 전개 연혁표**\n")
md.append("/ **작성: 2026-12-07, 수정: 2026-12-08(팩트체크 `03_팩트체크.md` 반영), 2026-12-14(정보공개서 연도별 수치 `06_전개경로_팩트체크.md` 반영).** 근거는 `04_솥밥카테고리_검토보고서.md`, `benchmark/korea/hansik.md`(2026-11-24)에서 확인한 것만 씀")
md.append("/ **근거 등급:** [원문] 페이지 직접 확인, [원문 2차] 정보공개서 재게시(2026 정보공개서는 2025년 실적), [검색요약] 검색 결과 요약에서만 확인, [사용자제공, 오픈업 추정] 실제 매출 아님.")
md.append("/ **단계 구분은 판단임 [추론].** 가맹사업 개시, 신규 진입자 성격, 가정간편식 확산을 기준으로 구분함. 2025~2026년은 성숙 신호와 순증 지표가 함께 있어 <성숙기 초입(추정)>으로 표기함. 2022~2025년 정보공개서 연도별 가맹점 수로 확정해야 함")
md.append("/ **서체:** 마크다운이라 맑은 고딕 지정 불가. 같은 내용의 HTML 판(`02_국내솥밥_연혁표.html`)은 맑은 고딕으로 지정함\n")
md.append("## **한눈에 보기**\n")
md.append("| **단계** | **시기** | **한 줄 요약** |\n| --- | --- | --- |")
for name, period, summ, _, _ in phases:
    md.append(f"| **{name}** | {period} | {summ} |")
md.append("")
md.append("## **연혁표**\n")
md.append("| **단계** | **시기** | **" + "** | **".join(l[1] for l in lanes) + "** |")
md.append("| --- | --- | --- | --- | --- | --- |")
for name, period, summ, _, events in phases:
    dates = []
    for d,_,_,_ in events:
        if d not in dates: dates.append(d)
    for d in dates:
        cells = []
        for code,_ in lanes:
            items = [f"{t} [{g}]" for dd,c,t,g in events if dd==d and c==code]
            cells.append("<br>".join(items) if items else "")
        md.append(f"| **{name}** | {d} | " + " | ".join(cells) + " |")
md.append("")
md.append("## **연혁에서 읽은 것 [추론]**\n")
md.append("/ **신규 진입자의 성격 변화:** 2017~2021년 가맹 개시 브랜드는 창업형 1인 솥밥임. 2025~2026년 새 솥밥 브랜드 3개(누룩, 찬장, 열두달화덕)는 모두 대기업 직영으로 나타남")
md.append("/ **순증 지속, 확장 무대 이동:** 2025년 가맹점 순증가율은 담솥 +18.9%, 동양솥밥 +30%, 본우리반상 +62.5%로 나타남. 같은 시기 해외(태국, 대만, 미국, 베트남)와 업종전환 매장도 함께 늘어남. 다만 상위 2개 브랜드는 신규 개점이 줄고 평균매출이 내려가는 중임")
md.append("/ **가정간편식 확산:** 햇반 솥반 누적 1,000만 개(2023-01) → 3,000만 개(2025-02)로 약 2년 소요. 냉동 솥밥도 출시됨")
md.append("/ **결합형은 입지가 매출을 좌우함:** 본우리반상은 병원 안 가맹점 1곳이 월 1.6억~1.9억, 나머지는 월 700만~4,000만원대로 나타남(오픈업 추정)")
md.append("")
md.append("## **확인 필요**\n")
md.append("/ 솔솥, 담솥 1호점 개점 연도. 솔솥 2025년 실적(2026 정보공개서 공개자료에 없음)")
md.append("/ 본우리반상 가맹 개시 연도(기사 2022년, 정보공개서 재게시 2016-02-03)")
md.append("/ 동양솥밥 여의도점 개점 월, 담솥 태국 마스터 프랜차이즈 계약일")
md.append("/ 솔솥 공식 목록 64개와 해외 매장수(2026-12-08 재대조 때 사이트 접속 불가)")
md.append("/ 공정위 정보공개서 연도별 가맹점 수(2022~2025)로 매장 수 추이를 같은 기준에 맞출 것")
open(f"{out_dir}/02_국내솥밥_연혁표.md","w",encoding="utf-8").write("\n".join(md)+"\n")

# ---------- html ----------
lane_color = {"T":"#5B6B7F","S":"#1F3A68","B":"#B03A2E","H":"#4E7D4A"}
e = html.escape
rows = []
for name, period, summ, bg, events in phases:
    dates = []
    for d,_,_,_ in events:
        if d not in dates: dates.append(d)
    first = True
    for d in dates:
        tds = []
        if first:
            tds.append(f'<td class="phase" rowspan="{len(dates)}" style="background:{bg}"><div class="pname">{e(name)}</div><div class="pperiod">{e(period)}</div><div class="psum">{e(summ)}</div></td>')
            first=False
        tds.append(f'<td class="date" style="background:{bg}">{e(d)}</td>')
        for code,_ in lanes:
            items = [(t,g) for dd,c,t,g in events if dd==d and c==code]
            inner = "".join(f'<div class="ev" style="border-left-color:{lane_color[code]}">{e(t)}<span class="g">{e(g)}</span></div>' for t,g in items)
            tds.append(f"<td>{inner}</td>")
        rows.append("<tr>"+"".join(tds)+"</tr>")
    rows.append('<tr class="gap"><td colspan="6"></td></tr>')
head = "".join(f'<th style="border-top:4px solid {lane_color[c]}">{e(n)}</th>' for c,n in lanes)
strip = "".join(f'<div class="seg" style="background:{bg}"><b>{e(n)}</b><span>{e(p)}</span></div>' for n,p,_,bg,_ in phases)
doc = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><title>국내 솥밥 트렌드와 사업 전개 연혁표</title>
<style>
*{{box-sizing:border-box}}
body{{font-family:'Malgun Gothic','맑은 고딕',sans-serif;font-weight:700;color:#1d2430;margin:0;padding:32px 40px;background:#fff}}
h1{{font-size:26px;margin:0 0 4px;color:#1F3A68}}
.rule{{height:2px;background:#1F3A68;margin:8px 0 14px}}
.lead{{font-size:15px;margin:0 0 18px;line-height:1.6}}
.lead em{{color:#B03A2E;font-style:normal}}
.strip{{display:flex;gap:4px;margin-bottom:18px}}
.seg{{flex:1;padding:10px 12px;border-radius:4px;font-size:14px;display:flex;justify-content:space-between;align-items:center}}
.seg span{{font-size:12px;color:#5b6575}}
table{{border-collapse:separate;border-spacing:0;width:100%;table-layout:fixed}}
th{{background:#1F3A68;color:#fff;font-size:13px;padding:9px 8px;text-align:left}}
th.c1{{width:15%}} th.c2{{width:7%}}
td{{vertical-align:top;padding:6px 6px;border-bottom:1px solid #e3e7ee;font-size:12.5px;line-height:1.45}}
td.phase{{border-right:1px solid #d5dbe5}}
.pname{{font-size:17px;color:#1F3A68}}
.pperiod{{font-size:12px;color:#5b6575;margin:2px 0 8px}}
.psum{{font-size:12px;line-height:1.5}}
td.date{{font-size:12.5px;color:#1F3A68;white-space:nowrap}}
.ev{{border-left:4px solid;padding:3px 6px;margin-bottom:4px;background:#fafbfd}}
.g{{display:block;font-size:10.5px;color:#7a8494;margin-top:2px}}
tr.gap td{{border:none;height:6px;padding:0}}
.read{{margin-top:20px;border:1px solid #d5dbe5;border-radius:4px}}
.read h2{{margin:0;background:#1F3A68;color:#fff;font-size:15px;padding:8px 12px}}
.read p{{margin:0;padding:6px 12px;font-size:13.5px;line-height:1.6;border-bottom:1px solid #eef1f5}}
.read p b{{color:#B03A2E}}
.foot{{margin-top:14px;font-size:11.5px;color:#6b7482;line-height:1.6}}
.banner{{margin-top:16px;background:#1F3A68;color:#fff;padding:10px 14px;font-size:14px;border-radius:3px}}
</style></head><body>
<h1>국내 솥밥 트렌드와 사업 전개 연혁표</h1>
<div class="rule"></div>
<p class="lead">솥밥은 10년 사이 핫플 메뉴에서 일상식으로 안착함. <em>2025년에도 가맹점은 순증했으나 새 브랜드는 대기업 직영으로 나오고 가정간편식이 수요를 나눠 가지므로, 현 단계는 성숙기 초입으로 추정해야 함</em></p>
<div class="strip">{strip}</div>
<table><thead><tr><th class="c1">단계</th><th class="c2">시기</th>{head}</tr></thead><tbody>
{''.join(rows)}
</tbody></table>
<div class="read"><h2>연혁에서 읽은 것 (추론)</h2>
<p><b>신규 진입자의 성격 변화 :</b> 2017~2021년 가맹 개시 브랜드는 창업형 1인 솥밥, 2025~2026년 새 솥밥 브랜드 3개(누룩, 찬장, 열두달화덕)는 모두 대기업 직영으로 나타남</p>
<p><b>순증 지속, 확장 무대 이동 :</b> 2025년 순증가율 담솥 +18.9%, 동양솥밥 +30%, 본우리반상 +62.5%. 같은 시기 해외와 업종전환 매장도 함께 늘어남. 다만 상위 2개 브랜드는 신규 개점 둔화(솔솥 29 → 19, 담솥 21 → 12), 평균매출 하락(담솥 8.43억 → 5.7억)</p>
<p><b>가정간편식 확산 :</b> 햇반 솥반 누적 1,000만 개(2023-01) → 3,000만 개(2025-02), 약 2년 소요</p>
<p><b>결합형은 입지가 매출을 좌우함 :</b> 본우리반상은 병원 안 가맹점 1곳이 월 1.6억~1.9억, 나머지는 월 700만~4,000만원대(오픈업 추정, 실제 매출 아님)</p>
</div>
<div class="banner">단계 이름은 추정임. 2022~2025년 정보공개서 연도별 가맹점 수로 확정 필요</div>
<p class="foot">근거 등급: 원문 = 페이지 직접 확인, 원문 2차 = 정보공개서 재게시(2026 정보공개서는 2025년 실적), 검색요약 = 검색 결과 요약에서만 확인, 오픈업 추정 = 사용자 제공 캡처의 국내 카드 결제 기반 추정치. 단계 구분은 판단임.<br>
확인 필요: 솔솥, 담솥 1호점 연도 / 본우리반상 가맹 개시 연도(기사 2022, 정보공개서 재게시 2016-02-03) / 동양솥밥 여의도점 개점 월 / 담솥 태국 마스터 프랜차이즈 계약일 / 솔솥 공식 목록 재대조 / 정보공개서 연도별 가맹점 수.<br>
작성 2026-12-07, 수정 2026-12-08(팩트체크 03 반영), 2026-12-14(정보공개서 연도별 수치 반영), 퓨처랩. 상세 근거와 출처는 04_솥밥카테고리_검토보고서.md.</p>
</body></html>"""
open(f"{out_dir}/02_국내솥밥_연혁표.html","w",encoding="utf-8").write(doc)
print("ok")
