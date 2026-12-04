"""한국어 문안 린터: AI 문체 신호, 번역투, 개연성 위험 표시를 찾는다.

사용법
  python3 lint_ko.py <파일...> [--genre report|ppt|copy|message|sns] [--json] [--evidence] [--quiet]
  cat 초안.txt | python3 lint_ko.py - --genre message

지원 형식: .md .txt .pptx .docx, 표준입력(-)
종료 코드: 높음(H) 신호가 있으면 1, 없으면 0. 훅이나 CI에서 그대로 쓸 수 있다.

이 스크립트는 '의심 위치'를 찾는 도구다. 걸린 문장이 모두 틀린 것은 아니다.
판단은 references/rules-ko.md 기준으로 사람이(또는 Claude가) 한다.
"""
import argparse
import json
import re
import sys
from pathlib import Path

# ---------------------------------------------------------------------------
# 패턴 사전. (코드, 등급, 이름, 정규식 목록, 고치는 방향)
# 등급: H 높음(거의 항상 고친다), M 중간(문맥 판단), L 낮음(밀도가 높을 때만 문제)
# ---------------------------------------------------------------------------

ABSTRACT = [
    "시너지", "고도화", "극대화", "선순환", "내재화", "인사이트", "패러다임", "생태계",
    "차별화된 경험", "가치 제고", "역량 강화", "경쟁력 강화", "경쟁력을 강화", "최적화된",
    "혁신적인", "획기적인", "새로운 지평", "니즈를 충족", "솔루션을 제공", "원활한",
    "다각화", "다변화", "체계적인", "효과적인", "효율적인", "전략적인", "지속 가능한 성장",
    "고객 중심", "가치를 창출", "의미 있는", "유의미한",
]
METAPHOR = [
    "무기", "게임 체인저", "게임체인저", "한 끗", "열쇠", "본질", "판을 바꾸", "판을 짜",
    "DNA", "퍼즐", "마중물", "첫 단추", "골든타임", "블루오션", "레드오션", "킬러 콘텐츠",
    "승부수", "방점", "화룡점정", "신의 한 수", "치트키",
]
CONNECTIVE = [
    r"^결국[, ]", r"^즉[, ]", r"다시 말해", r"이는 .{1,20}(을|를) 의미", r"라는 점에서",
    r"^핵심은", r"중요한 것은", r"^무엇보다", r"한마디로", r"^요컨대", r"주목할 (점|만한)",
    r"그렇다면", r"^이처럼", r"^이렇듯",
]
TRANSLATIONESE = [
    (r"에 있어(서)?", "'~에서'로"),
    (r"(을|를) 가지고 있", "'~가 있다'로"),
    (r"로부터의", "'~에서 온'으로"),
    (r"되어지|되어진|하여지", "피동 겹침, '~된다'로"),
    (r"하는 것이 (필요|중요)하다", "'~해야 한다' 또는 개조식 '~필요'로"),
    (r"할 필요가 있", "'~해야 한다'로"),
    (r"에 의해(서)? ", "주어를 앞으로"),
    (r"함에 따라", "'~하면서', '~해서'로"),
    (r"하는 데 있어", "'~할 때'로"),
    (r"에 대한 .{1,8}에 대한", "'에 대한' 겹침"),
    (r"(으)?로 인해", "'~ 때문에', '~로'로"),
    (r"것으로 사료", "'~로 판단함'으로"),
]
HEDGE = [r"수 있습니다", r"수 있다\.", r"것으로 보입니다", r"것으로 보인다", r"가능성이 있",
         r"것으로 예상", r"할 것으로 기대", r"수도 있"]
INTENSIFIER = ["매우", "굉장히", "엄청난", "완벽한", "압도적", "최고의", "놀라운", "반드시 필요",
               "극히", "대단히", "확실히"]
CONTRAST = [r"(이|가) 아니라", r"단순히 .{1,20}(이|가)? ?아닌", r"뿐만 아니라", r"그 이상"]
COPY_CLICHE = [
    "인생맛집", "인생 맛집", "힐링", "소확행", "감성 가득", "오감 만족", "입안 가득", "풍미 가득",
    "정성 가득", "맛있는 행복", "특별한 경험", "잊지 못할", "미식의 세계", "진정한 맛",
    "남다른", "프리미엄한", "트렌디한", "MZ", "가성비 갑", "역대급", "끝판왕", "맛의 향연",
    "행복한 한 끼", "특별한 하루", "당신만을 위한", "새로운 경험", "차원이 다른",
]
# 보고서에서 독자가 모르는 조어, 압축 구어 (2026-12-04 사용자 피드백: 문안이 어렵다)
REPORT_COINAGE = [
    ("맛집화", "'1차 검증(시장 검증)' 또는 '손님이 찾아오는 매장이 됐는가'로"),
    ("맛집 판정", "'1차 검증'으로"),
    ("운영 이전", "'운영 재현성 검증(다른 매장, 다른 점장도 같은 품질)'으로"),
    ("알리기", "'마케팅'으로"),
    ("프렙", "'식재료 사전 준비'로"),
    ("막히면", "'확보하지 못하면' 등 무엇이 안 되는지 그대로"),
    ("흔들린", "'어려움을 겪은'으로"),
    ("이름으로 부르", "'대표 메뉴를 보고 찾아오는'으로"),
    ("이름을 대고", "'대표 메뉴를 보고'로"),
    ("팀을 빼고", "'기존 핵심 인력 없이'로"),
    ("직, 가맹", "'직영점과 가맹점'으로"),
    ("확인 없이", "위험이 가볍게 들림. 사실이면 근거는 노트로"),
]
MESSAGE_TELL = [
    "언제든지 편하게", "도움이 되셨으면", "도움이 되길 바랍니다", "말씀드리고자 합니다",
    "궁금하신 점이 있으시면", "부담 갖지 마시고", "좋은 하루 되세요", "진심으로 감사",
    "귀중한 시간", "소중한 의견", "다름이 아니라",
]

SENT_LIMIT = {"report": 70, "ppt": 60, "copy": 30, "message": 60, "sns": 50}


def load_text(path):
    if path == "-":
        return sys.stdin.read()
    p = Path(path)
    suf = p.suffix.lower()
    if suf == ".pptx":
        from pptx import Presentation
        out = []
        for i, slide in enumerate(Presentation(p).slides, 1):
            out.append(f"## [슬라이드 {i}]")
            stack = list(slide.shapes)
            while stack:
                sh = stack.pop(0)
                if sh.shape_type == 6:
                    stack = list(sh.shapes) + stack
                    continue
                if sh.has_text_frame:
                    for para in sh.text_frame.paragraphs:
                        t = "".join(r.text for r in para.runs).strip()
                        if t:
                            out.append(t)
                if getattr(sh, "has_table", False) and sh.has_table:
                    for row in sh.table.rows:
                        out.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n".join(out)
    if suf == ".docx":
        import docx
        return "\n".join(par.text for par in docx.Document(p).paragraphs)
    return p.read_text(encoding="utf-8")


def iter_lines(text):
    """코드 블록, 프론트매터, 린트 제외 구간을 뺀 (줄번호, 줄)."""
    in_code = in_front = skip = False
    for n, line in enumerate(text.splitlines(), 1):
        s = line.strip()
        if n == 1 and s == "---":
            in_front = True
            continue
        if in_front:
            if s == "---":
                in_front = False
            continue
        if s.startswith("```"):
            in_code = not in_code
            continue
        if "lint-ko: off" in s:
            skip = True
            continue
        if "lint-ko: on" in s:
            skip = False
            continue
        if in_code or skip or not s:
            continue
        yield n, line


def sentences(line):
    body = re.sub(r"^\s*([#>/\-*]+|\d+[.)])\s*", "", line)
    for part in re.split(r"(?<=[.?!다함임음요])(?:\s+|$)", body):
        part = part.strip()
        if part:
            yield part


def add(hits, code, sev, name, n, snippet, fix, key=None):
    """key가 있으면 줄 전체 대신 그 말 앞뒤만 보여 준다."""
    t = snippet.strip()
    if key and key in t and len(t) > 60:
        i = t.index(key)
        t = ("…" if i > 25 else "") + t[max(0, i - 25):i + len(key) + 25] + ("…" if i + len(key) + 25 < len(t) else "")
    hits.append({"code": code, "sev": sev, "name": name, "line": n, "text": t[:90], "fix": fix})


def lint(text, genre="report", evidence=False):
    hits = []
    lines = list(iter_lines(text))
    total_chars = sum(len(l) for _, l in lines) or 1
    hedge_count = contrast_count = 0
    endings = []

    for n, line in lines:
        s = line.strip()
        # PPT는 "담당: ~" 같은 라벨이 많아, 헤드라인(긴 평서문)만 헤드라인으로 본다
        is_heading = s.startswith("#") or (genre == "ppt" and len(s) > 40 and s.rstrip().endswith(("다.", "다", "?", "!")))
        is_table = s.startswith("|") or " | " in s

        for w in ABSTRACT:
            if w in s:
                add(hits, "A1", "H", "추상 명사", n, s, f"'{w}' 대신 구체적 행동, 숫자, 대상으로", w)
        for w in METAPHOR:
            if re.search(rf"(?<![가-힣]){re.escape(w)}", s):
                add(hits, "A2", "M", "선언형 은유", n, s, f"'{w}'가 가리키는 것을 그대로 쓴다", w)
        for pat in CONNECTIVE:
            if re.search(pat, s.lstrip("/#-* ")):
                add(hits, "A3", "M", "설명조 연결어", n, s, "지우고 문장이 서는지 본다")
        for pat, fix in TRANSLATIONESE:
            if re.search(pat, s):
                add(hits, "A4", "M", "번역투", n, s, fix)
        for w in INTENSIFIER:
            if w in s:
                add(hits, "A5", "L", "과장 쿠션", n, s, f"'{w}' 삭제, 정도는 숫자로", w)
        for pat in CONTRAST:
            if re.search(pat, s):
                contrast_count += 1
                if contrast_count > 1:
                    add(hits, "A6", "H", "대구 공식 반복", n, s, "문서당 1회. 뒤의 말(B)만 남긴다")
        for pat in HEDGE:
            hedge_count += len(re.findall(pat, s))
        if re.search(r", (그리고|및|또한) [^,]{1,20}$|, 그리고 ", s):
            add(hits, "A7", "L", "세 개 나열 리듬", n, s, "실제 개수대로. 억지로 셋을 맞추지 않는다")
        if is_heading and not is_table:
            h = s.lstrip("# ")
            if re.search(r"[가-힣A-Za-z]\s*:\s*\S", h) and not re.match(r"^\[?슬라이드", h):
                add(hits, "A8", "M", "콜론 헤드라인", n, s, "평서형 결론 문장으로")
            if h.endswith("?") or h.endswith("!"):
                add(hits, "A8", "M", "질문·감탄 헤드라인", n, s, "평서형 결론 문장으로")
        if "·" in s and re.match(r"^\s*·", line):
            add(hits, "A9", "L", "가운뎃점 글머리", n, s, "글머리는 '/'로")
        if "—" in s or " – " in s:
            add(hits, "A9", "M", "엠대시", n, s, "쉼표나 문장 분리로")
        if re.search(r"[\U0001F300-\U0001FAFF]", s) and genre != "sns":
            add(hits, "A9", "L", "이모지", n, s, "보고서·메일에서는 뺀다")
        if genre in ("copy", "sns", "ppt"):
            for w in COPY_CLICHE:
                if w in s:
                    add(hits, "C1", "H", "상투 광고어", n, s, f"'{w}' 대신 메뉴, 가격, 장면", w)
        if genre in ("report", "ppt"):
            for w, fix in REPORT_COINAGE:
                if w in s:
                    add(hits, "B1", "H", "조어·압축 구어", n, s, fix, w)
        if genre == "message":
            for w in MESSAGE_TELL:
                if w in s:
                    add(hits, "M1", "M", "AI 메일 상투구", n, s, f"'{w}' 빼고 실제 용건으로 바로", w)

        # 개연성 위험
        for m in re.finditer(r"[\"“]([^\"”]{8,})[\"”]", s):
            q, after, before = m.group(1), s[m.end():m.end() + 25], s[max(0, m.start() - 15):m.start()]
            sourced = re.search(r"\[(원문|리뷰|인터뷰|설문|출처|사용자)", s) or \
                re.match(r"\s*[(\[][^)\]]*(리뷰|인터뷰|설문|원문|출처|보도|기사)", after) or \
                re.search(r"(리뷰|인터뷰|설문|보도|기사)(에|에서|에는)?\s*$", before)
            if not sourced and "가안" not in s:
                add(hits, "P1", "H", "출처 없는 인용", n, f"\"{q}\"",
                    "실제 발화면 출처 표시, 기획 문구면 따옴표 빼고 '컨셉 문구(가안)'")
        if evidence and re.search(r"\d[\d,.]*\s*(%|억|만 ?원|원|개|곳|배|명)", s) \
                and not re.search(r"\[[^\]]*(확인|추정|검색|추론|원문|사용자)[^\]]*\]", s):
            add(hits, "P2", "M", "근거 태그 없는 숫자", n, s, "[사용자확인] [원문확인] [검색요약] [추론] 중 하나")
        if re.search(r"\d+(\.\d+)?%p?", s) and re.search(r"(약|대략|추정)", s) is None \
                and re.search(r"\d+\.\d+%", s):
            add(hits, "P5", "L", "과한 정밀도", n, s, "소수점 퍼센트의 출처 확인, 없으면 범위로")

        if not is_table:
            for sent in sentences(s):
                lim = SENT_LIMIT.get(genre, 70)
                if len(sent) > lim:
                    add(hits, "S1", "M" if len(sent) > lim * 1.5 else "L", "긴 문장", n, sent,
                        f"{len(sent)}자. {lim}자 안으로 나누거나 한 사실만 남긴다")
                endings.append((n, sent[-3:]))

    # 문서 단위 판정
    per_k = hedge_count / (total_chars / 1000)
    if hedge_count >= 3 and per_k > 2:
        add(hits, "A10", "M", "얼버무림 밀도", 0,
            f"'~수 있다/~로 보인다'류 {hedge_count}회 (1천 자당 {per_k:.1f})",
            "판단은 판단이라고, 미확인은 '확인 필요'라고 쓴다")
    run = 1
    for i in range(1, len(endings)):
        run = run + 1 if endings[i][1] == endings[i - 1][1] else 1
        if run == 4:
            add(hits, "S2", "L", "같은 어미 반복", endings[i][0], f"'…{endings[i][1]}' 4문장 연속",
                "어미나 문장 길이를 바꾼다")
    return hits, total_chars


def score(hits, chars):
    w = {"H": 5, "M": 2, "L": 0.5}
    penalty = sum(w[h["sev"]] for h in hits) / max(chars / 1000, 1)
    return max(0, round(100 - penalty * 4))


def report(path, hits, chars, quiet):
    sc = score(hits, chars)
    cnt = {k: sum(1 for h in hits if h["sev"] == k) for k in "HML"}
    print(f"\n### {path}  |  {chars}자  |  점수 {sc}/100  |  높음 {cnt['H']} 중간 {cnt['M']} 낮음 {cnt['L']}")
    if not hits:
        print("걸린 곳 없음.")
        return
    by = {}
    for h in hits:
        by.setdefault((h["code"], h["name"]), []).append(h)
    print("\n| 코드 | 신호 | 건수 |\n| --- | --- | --- |")
    for (c, nm), hs in sorted(by.items(), key=lambda x: ("HML".index(x[1][0]["sev"]), x[0])):
        print(f"| {c} | {nm} | {len(hs)} |")
    if quiet:
        return
    print()
    for h in sorted(hits, key=lambda x: ("HML".index(x["sev"]), x["line"])):
        loc = f"L{h['line']}" if h["line"] else "문서"
        print(f"[{h['sev']}] {h['code']} {loc} {h['name']}: {h['text']}\n      → {h['fix']}")


def main():
    ap = argparse.ArgumentParser(description="한국어 문안 린터")
    ap.add_argument("files", nargs="+")
    ap.add_argument("--genre", default="report", choices=list(SENT_LIMIT))
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--evidence", action="store_true", help="근거 태그 없는 숫자도 표시")
    ap.add_argument("--quiet", action="store_true", help="요약표만")
    a = ap.parse_args()
    any_high = False
    out = {}
    for f in a.files:
        genre = a.genre
        if f.lower().endswith(".pptx") and genre == "report":
            genre = "ppt"
        hits, chars = lint(load_text(f), genre, a.evidence)
        any_high |= any(h["sev"] == "H" for h in hits)
        if a.json:
            out[f] = {"score": score(hits, chars), "chars": chars, "hits": hits}
        else:
            report(f, hits, chars, a.quiet)
    if a.json:
        print(json.dumps(out, ensure_ascii=False, indent=1))
    sys.exit(1 if any_high else 0)


if __name__ == "__main__":
    main()
