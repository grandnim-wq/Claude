"""클로드-GPT 교차 검토 도구.

클로드가 쓴 결과물을 GPT가 반박하고, 클로드가 반박을 분류(수용, 기각, 확인 필요)한다.
이 스크립트는 GPT 호출과 기록만 맡는다. 분류와 수정은 세션의 클로드가 한다.

하위 명령
  pack    <파일.pptx|md> --out <pack.md> [--no-mask]
          검토 패키지 생성: 확정 사실 + 장별 문안과 노트. 기본은 민감어 가림.
  review  --pack <pack.md> --round N --out <roundN_gpt.json> [--triage <round(N-1)_triage.json>...] [--model M]
          GPT에 반박 요청. 2회차부터는 이전 회차 분류 결과를 함께 보낸다.
  log     --dir <교차검토 폴더> --out <원본_교차검토.md>
          회차별 GPT 반박과 클로드 분류를 사람이 읽는 기록으로 합친다.
  models  사용 가능한 모델 목록.

인증: 환경의 네트워크 시크릿이 api.openai.com 요청에 키를 넣는다. OPENAI_API_KEY가 없으면
자리표시 값을 보내고 프록시가 실제 키로 바꾼다. 키를 파일이나 로그에 쓰지 않는다.
모델: --model 또는 환경변수 CROSS_REVIEW_MODEL.
"""
import argparse
import json
import os
import re
import ssl
import sys
import urllib.error
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROMPTS = HERE.parent / "prompts"
API = "https://api.openai.com/v1"

# 기본 가림 목록. 회사 밖 모델로 보내기 전에 바꾼다. 필요하면 --mask-file로 덮어쓴다.
DEFAULT_MASK = {
    "자문밖": "공항 한식 매장A",
    "미소정": "공항 일식 매장B",
    "오므토토마토": "오므라이스 브랜드",
    "밀리언즈": "공항 베이커리C",
    "은주정": "김치찌개 전문점",
    "을지깐깐": "쌀국수 참고 매장",
    "삼산회관": "김치 참고 브랜드",
    "청춘연가": "김치구이 참고 브랜드",
    "피자덕후": "피자 참고 매장",
    "피자힙": "피자 참고 매장",
    "미몽": "중식 참고 매장",
    "타코부스": "멕시칸 참고 매장",
}
LOSS_PATTERNS = [r"매출 대비 수익이 발생하지 않[^\s.,)]*", r"손익이 맞지 않[^\s.,)]*", r"월 약 ?\d+억 원 적자[^\s.,)]*"]


def mask_text(t, mapping):
    for k, v in sorted(mapping.items(), key=lambda x: -len(x[0])):
        t = t.replace(k, v)
    for p in LOSS_PATTERNS:
        t = re.sub(p, "[손익 정보 비공개]", t)
    return t


def confirmed_facts(root):
    md = (root / "CLAUDE.md").read_text(encoding="utf-8")
    m = re.search(r"## 확정된 사실.*?\n(.*?)\n## ", md, re.S)
    return m.group(1).strip() if m else ""


def pptx_pack(path):
    from pptx import Presentation
    out = []
    for i, slide in enumerate(Presentation(path).slides, 1):
        out.append(f"\n### {i}쪽")
        stack = list(slide.shapes)
        while stack:
            sh = stack.pop(0)
            if sh.shape_type == 6:
                stack = list(sh.shapes) + stack
                continue
            if sh.has_text_frame:
                t = "\n".join("".join(r.text for r in p.runs) for p in sh.text_frame.paragraphs).strip()
                if t:
                    out.append(t)
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    out.append("| " + " | ".join(c.text.strip().replace("\n", " ") for c in row.cells) + " |")
        if slide.has_notes_slide:
            n = slide.notes_slide.notes_text_frame.text.strip()
            if n:
                out.append(f"[노트] {n}")
    return "\n".join(out)


def cmd_pack(a):
    root = Path(a.root).resolve()
    src = Path(a.file)
    body = pptx_pack(src) if src.suffix.lower() == ".pptx" else src.read_text(encoding="utf-8")
    facts = confirmed_facts(root)
    issues = Path(a.issues).read_text(encoding="utf-8") if a.issues else ""
    pack = (f"# 검토 대상: {src.name}\n\n"
            f"## 독자와 용도\n{a.audience}\n\n"
            f"## 근거 표시 규칙\n[사용자확인] 사용자가 직접 확인, [원문확인] 원문을 열어 본 자료, "
            f"[검색요약] 검색 요약, [추론] 작성자 판단. 대괄호 [ ]는 아직 비어 있는 값.\n\n"
            f"## 확정된 사실 (사용자 확인, 반박 대상 아님. 다만 결과물이 이것과 어긋나면 지적)\n{facts}\n\n"
            + (f"## 작성자가 남긴 쟁점\n{issues}\n\n" if issues else "")
            + f"## 본문\n{body}\n")
    if not a.no_mask:
        mapping = dict(DEFAULT_MASK)
        if a.mask_file:
            mapping.update(json.loads(Path(a.mask_file).read_text(encoding="utf-8")))
        pack = mask_text(pack, mapping)
    Path(a.out).write_text(pack, encoding="utf-8")
    left = [k for k in DEFAULT_MASK if k in pack]
    print(f"written {a.out} ({len(pack)}자, 가림 {'끔' if a.no_mask else '켬'})")
    if left:
        print("경고: 가림 뒤에도 남은 이름:", ", ".join(left))


def call(path, payload=None, method=None):
    key = os.environ.get("OPENAI_API_KEY", "sk-proxy-injected")
    data = json.dumps(payload).encode() if payload is not None else None
    req = urllib.request.Request(API + path, data=data, method=method or ("POST" if data else "GET"),
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=600, context=ssl.create_default_context()) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        body = e.read().decode(errors="replace")[:500]
        sys.exit(f"OpenAI API 오류 {e.code}: {body}")


def cmd_models(a):
    ids = sorted(m["id"] for m in call("/models")["data"])
    print("\n".join(i for i in ids if re.match(r"(gpt|o\d|chatgpt)", i)))


def cmd_review(a):
    model = a.model or os.environ.get("CROSS_REVIEW_MODEL")
    if not model:
        sys.exit("모델을 정하세요: --model 또는 CROSS_REVIEW_MODEL (목록: cross_review.py models)")
    system = (PROMPTS / "reviewer_system.md").read_text(encoding="utf-8")
    user = [Path(a.pack).read_text(encoding="utf-8")]
    if a.round == 1:
        user.append((PROMPTS / "round1.md").read_text(encoding="utf-8"))
    else:
        for t in a.triage or []:
            user.append(f"\n## 이전 회차 클로드 분류 ({Path(t).name})\n```json\n{Path(t).read_text(encoding='utf-8')}\n```")
        user.append((PROMPTS / "round_next.md").read_text(encoding="utf-8").replace("{N}", str(a.round)))
    payload = {"model": model, "response_format": {"type": "json_object"},
               "messages": [{"role": "system", "content": system}, {"role": "user", "content": "\n\n".join(user)}]}
    res = call("/chat/completions", payload)
    content = res["choices"][0]["message"]["content"]
    try:
        data = json.loads(content)
    except json.JSONDecodeError:
        Path(a.out).with_suffix(".raw.txt").write_text(content, encoding="utf-8")
        sys.exit("GPT 응답이 JSON이 아님. raw 파일 확인")
    data["_meta"] = {"model": res.get("model", model), "round": a.round, "usage": res.get("usage")}
    Path(a.out).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    obj = data.get("objections", [])
    hi = sum(1 for o in obj if o.get("severity") == "높음")
    print(f"written {a.out} | 반박 {len(obj)}건 (높음 {hi}) | 재반박 {len(data.get('disagree_with_claude', []))}건 | "
          f"토큰 {res.get('usage', {}).get('total_tokens')}")


def cmd_log(a):
    d = Path(a.dir)
    rounds = sorted(d.glob("round*_gpt.json"), key=lambda p: int(re.search(r"round(\d+)", p.name).group(1)))
    out = [f"# 교차 검토 기록 ({d.name})\n", "/ GPT는 반박만, 수정과 분류는 클로드. 갈린 항목은 사용자 결정.\n"]
    for g in rounds:
        n = re.search(r"round(\d+)", g.name).group(1)
        gd = json.loads(g.read_text(encoding="utf-8"))
        tri = d / f"round{n}_triage.json"
        td = {t["id"]: t for t in json.loads(tri.read_text(encoding="utf-8"))} if tri.exists() else {}
        meta = gd.get("_meta", {})
        out.append(f"\n## {n}회차 (모델 {meta.get('model')})\n\n**GPT 판정**: {gd.get('verdict', '')}\n")
        if gd.get("disagree_with_claude"):
            out.append("\n**GPT 재반박**\n\n| id | 이유 |\n| --- | --- |")
            out += [f"| {x.get('id')} | {x.get('reason', '')} |" for x in gd["disagree_with_claude"]]
        out.append("\n| id | 쪽 | 입장 | 등급 | GPT 반박 | 클로드 분류 | 이유, 반영 |\n| --- | --- | --- | --- | --- | --- | --- |")
        for o in gd.get("objections", []):
            t = td.get(o.get("id"), {})
            out.append(f"| {o.get('id')} | {o.get('slide')} | {o.get('role')} | {o.get('severity')} | "
                       f"{o.get('objection', '')} | **{t.get('decision', '미분류')}** | {t.get('reason', '')} {t.get('change', '')} |")
    open_items = []
    for tri in d.glob("round*_triage.json"):
        open_items += [t for t in json.loads(tri.read_text(encoding="utf-8")) if t.get("decision") in ("확인 필요", "사용자 결정")]
    if open_items:
        out.append("\n## 사용자 결정표\n\n| id | 쟁점 | 클로드 의견 |\n| --- | --- | --- |")
        out += [f"| {t['id']} | {t.get('issue', t.get('reason', ''))} | {t.get('claude_view', t.get('change', ''))} |" for t in open_items]
    Path(a.out).write_text("\n".join(out) + "\n", encoding="utf-8")
    print("written", a.out)


def main():
    ap = argparse.ArgumentParser(description="클로드-GPT 교차 검토")
    sp = ap.add_subparsers(dest="cmd", required=True)
    p = sp.add_parser("pack")
    p.add_argument("file")
    p.add_argument("--out", required=True)
    p.add_argument("--root", default=".")
    p.add_argument("--audience", default="회장 보고. 경영기획실 임원, 컨세션사업본부 전무 동석. 업계 20년 차 독자.")
    p.add_argument("--issues", help="작성자가 남긴 쟁점 md 파일")
    p.add_argument("--no-mask", action="store_true")
    p.add_argument("--mask-file", help='추가 가림 JSON {"원문": "대체어"}')
    p.set_defaults(f=cmd_pack)
    r = sp.add_parser("review")
    r.add_argument("--pack", required=True)
    r.add_argument("--round", type=int, default=1)
    r.add_argument("--triage", nargs="*")
    r.add_argument("--model")
    r.add_argument("--out", required=True)
    r.set_defaults(f=cmd_review)
    lg = sp.add_parser("log")
    lg.add_argument("--dir", required=True)
    lg.add_argument("--out", required=True)
    lg.set_defaults(f=cmd_log)
    sp.add_parser("models").set_defaults(f=cmd_models)
    a = ap.parse_args()
    a.f(a)


if __name__ == "__main__":
    main()
