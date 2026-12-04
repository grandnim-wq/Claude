"""아모제 보고용 PPT 형식 점검기.

사용자 양식(F&B 프랜차이즈 사업전개 전략안)과 문체 규칙을 기계로 확인한다.
  python3 check_deck.py <파일.pptx> [--avoid 가맹 --avoid 맛집화] [--json]
점검: 헤드라인 길이(<=104자)와 종결(~함, ~임, ~음, ~됨, ~요청 등 명사형),
      배너 길이(<=46자)와 종결(서술형 '~다', '~니다' 금지), 피할 단어 건수(노트 제외),
      헤드라인과 배너가 같은 말을 되풀이하는지.
"""
import argparse
import json
import re
import sys

from pptx import Presentation
from pptx.util import Emu

HEAD_END = re.compile(r"(함|임|음|됨|있음|없음|필요|요청|추진|구축|수립|확보|마련|정립|완성|설정|검토|결정|보고)\.?$")
BANNER_BAD = re.compile(r"(다|니다|요)\.?$")


def texts(slide):
    stack = list(slide.shapes)
    while stack:
        sh = stack.pop(0)
        if sh.shape_type == 6:
            stack = list(sh.shapes) + stack
            continue
        yield sh


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--avoid", action="append", default=None, help="본문에서 줄일 단어 (기본: 가맹)")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    avoid = a.avoid or ["가맹"]
    prs = Presentation(a.file)
    issues, counts = [], {w: [] for w in avoid}
    for i, s in enumerate(prs.slides, 1):
        head = banner = None
        for sh in texts(s):
            if getattr(sh, "has_table", False) and sh.has_table:
                body = " ".join(c.text for r in sh.table.rows for c in r.cells)
            elif sh.has_text_frame:
                body = sh.text_frame.text
            else:
                continue
            for w in avoid:
                if w in body:
                    counts[w].append((i, body.count(w)))
            if not sh.has_text_frame:
                continue
            t = sh.text_frame.text.strip()
            if sh.name == "headline":
                head = t
            elif sh.top is not None and abs(Emu(sh.top).inches - 6.5) < 0.05 and t:
                banner = t
        if i == 1:
            continue
        if head:
            if len(head) > 104:
                issues.append((i, "헤드라인 김", f"{len(head)}자", head[:40]))
            if not HEAD_END.search(head):
                issues.append((i, "헤드라인 종결", "~함/~임/~필요 등 명사형으로", head[-25:]))
        else:
            issues.append((i, "헤드라인 없음", "", ""))
        if banner:
            if len(banner) > 46:
                issues.append((i, "배너 김", f"{len(banner)}자", banner))
            if BANNER_BAD.search(banner):
                issues.append((i, "배너 종결", "명사형 결론으로", banner))
            if head and banner[:12] in head:
                issues.append((i, "배너 반복", "헤드라인을 되풀이함", banner))
    total = {w: sum(n for _, n in v) for w, v in counts.items()}
    if a.json:
        print(json.dumps({"issues": issues, "avoid": {w: counts[w] for w in avoid}, "total": total}, ensure_ascii=False, indent=1))
    else:
        print(f"# {a.file} ({len(prs.slides)}쪽)")
        for w in avoid:
            pages = ", ".join(f"{p}쪽({n})" for p, n in counts[w]) or "없음"
            print(f"피할 단어 '{w}': {total[w]}회 / {pages}")
        if not issues:
            print("형식 문제 없음")
        for it in issues:
            print(f"{it[0]}쪽 | {it[1]} | {it[2]} | {it[3]}")
    sys.exit(1 if issues else 0)


if __name__ == "__main__":
    main()
