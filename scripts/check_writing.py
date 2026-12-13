#!/usr/bin/env python3
"""[김태원 카피라이팅] 점검기.

산출물(.pptx .docx .md .txt .html)에서 AI 티 나는 표현, 금지 기호, 반복 동사,
원문에서 확인된 오탈자를 찾아 줄 단위로 알려 준다. 고치지는 않는다.

사용법: python3 scripts/check_writing.py 파일1 [파일2 ...]
"""
import re
import sys
from collections import Counter
from pathlib import Path

BANNED = {
    r"에 있어서?": "~에서, ~할 때",
    r"함에 있어": "~할 때",
    r"라고 할 수 있(습니다|음|다)": "~임",
    r"라 할 수 있": "~임",
    r"하는 것이 중요(합니다|함|하다)": "~해야 함",
    r"을 가지고 있|를 가지고 있": "~이 있음, ~을 보유",
    r"것으로 보입니다": "근거 + ~로 판단됨",
    r"다양한": "무엇이 몇 개인지",
    r"효과적(인|으로)": "결과 수치로",
    r"혁신적": "무엇이 달라졌는지",
    r"획기적": "무엇이 달라졌는지",
    r"시너지": "실제 결과",
    r"가치를 (제공|창출|선사)": "실제 결과",
    r"경험을 선사": "실제 결과",
    r"여정": "삭제",
    r"생태계": "구체 대상",
    r"제고": "올림, 늘림",
    r"도모": "추진, 확보",
    r"기여(했|하|함)": "견인, 달성",
    r"단순히 .{1,20}(이|가) 아니라": "결론만",
    r"뿐만 아니라": "A, B",
    r"궁극적으로": "삭제",
    r"결론적으로": "따라서",
    r"무엇보다": "삭제",
    r"핵심은 ": "결론 문장을 바로",
    r"만들어냅니다|이끌어냅니다|만들어 냅니다|이끌어 냅니다": "~을 만듦, ~을 견인",
    r"[가-힣]+일까요\?": "평서문",
}

SYMBOLS = {
    "—": "줄표 금지",
    "–": "줄표 금지",
    "…": "말줄임표 금지",
    "!": "느낌표 금지",
}

TYPOS = {
    "폭팔": "폭발",
    "구척": "구축",
    "성대적": "상대적",
    "역활": "역할",
    "높음편": "높은 편",
    "설정되있": "설정되어 있",
    "펜데믹": "팬데믹",
    "컨텐츠": "콘텐츠",
}

EMOJI = re.compile("[\U0001F300-\U0001FAFF☀-➿]")
WATCH_VERBS = ["구축", "극대화", "확보", "견인", "고도화", "표준화", "정립", "도출"]


def lines_from(path: Path):
    suf = path.suffix.lower()
    if suf == ".pptx":
        from pptx import Presentation

        prs = Presentation(str(path))
        for i, slide in enumerate(prs.slides, 1):
            out = []

            def walk(shape):
                if shape.shape_type == 6:
                    for s in shape.shapes:
                        walk(s)
                    return
                if shape.has_text_frame:
                    out.extend(p.text for p in shape.text_frame.paragraphs)
                if getattr(shape, "has_table", False) and shape.has_table:
                    for row in shape.table.rows:
                        out.extend(c.text for c in row.cells)

            for sh in slide.shapes:
                walk(sh)
            for t in out:
                if t.strip():
                    yield f"슬라이드 {i}", t
    elif suf == ".docx":
        import docx

        d = docx.Document(str(path))
        for i, p in enumerate(d.paragraphs, 1):
            if p.text.strip():
                yield f"문단 {i}", p.text
        for t in d.tables:
            for row in t.rows:
                for c in row.cells:
                    if c.text.strip():
                        yield "표", c.text
    else:
        text = path.read_text(encoding="utf-8", errors="ignore")
        if suf in (".html", ".htm"):
            text = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", text, flags=re.S)
            text = re.sub(r"<[^>]+>", "\n", text)
        for i, t in enumerate(text.splitlines(), 1):
            if t.strip():
                yield f"{i}행", t


def check(path: Path) -> int:
    hits = 0
    per_unit = {}
    for where, line in lines_from(path):
        for pat, fix in BANNED.items():
            if re.search(pat, line):
                print(f"  [표현] {where}: '{re.search(pat, line).group(0)}' → {fix}\n         {line.strip()[:90]}")
                hits += 1
        for sym, why in SYMBOLS.items():
            if sym in line:
                print(f"  [기호] {where}: {why}\n         {line.strip()[:90]}")
                hits += 1
        if EMOJI.search(line):
            print(f"  [기호] {where}: 이모지 금지\n         {line.strip()[:90]}")
            hits += 1
        for typo, right in TYPOS.items():
            if typo in line:
                print(f"  [맞춤법] {where}: '{typo}' → '{right}'")
                hits += 1
        unit = where if where.startswith("슬라이드") else "문서"
        c = per_unit.setdefault(unit, Counter())
        for v in WATCH_VERBS:
            c[v] += line.count(v)
    for unit, c in per_unit.items():
        for v, n in c.items():
            if n > 3:
                print(f"  [반복] {unit}: '{v}' {n}회 사용, 3회 이하로 줄일 것")
                hits += 1
    return hits


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    total = 0
    for arg in sys.argv[1:]:
        p = Path(arg)
        print(f"\n== {p.name}")
        n = check(p)
        print(f"  지적 {n}건" if n else "  지적 없음")
        total += n
    sys.exit(1 if total else 0)


if __name__ == "__main__":
    main()
