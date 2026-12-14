#!/usr/bin/env python3
"""김태원 카피라이팅 점검 스크립트 (SKILL.md 10장 4~6번 + 8장 맞춤법).

사용: python3 check_writing.py 파일 [파일 ...]
지원: .md .txt .docx .pptx .xlsx
결과: 문제마다 한 줄 출력. 문제가 있으면 종료코드 1.
"""
import re, sys, zipfile, html
from collections import Counter
from pathlib import Path

BANNED = [  # 7장 금지 목록: (패턴, 대신 쓸 말)
    (r'에 있어서?', '~에서, ~할 때'), (r'함에 있어', '~할 때'),
    (r'라고? 할 수 있(습니다|음|다)', '~임'), (r'하는 것이 중요', '~해야 함'),
    (r'을 가지고 있|를 가지고 있', '~이 있음, ~을 보유'),
    (r'것으로 보입니다', '근거 + ~로 판단됨, 없으면 추정 표시'),
    (r'다양한', '무엇이 몇 개인지'), (r'효과적인', '구체적 결과'), (r'혁신적인', '구체적 차이'),
    (r'획기적인', '구체적 차이'), (r'차별화된', '무엇과 어떻게 다른지'),
    (r'시너지', '실제 결과'), (r'가치 ?제공', '실제 결과'), (r'경험(을)? 선사', '실제 결과'),
    (r'여정', '실제 결과'), (r'생태계', '실제 결과'),
    (r'제고', '올림, 늘림'), (r'도모', '올림, 확보'), (r'기여', '확보, 견인'),
    (r'단순히 .{1,20}(이|가) 아니라', '결론만'), (r'뿐만 아니라', 'A, B'),
    (r'궁극적으로|결론적으로|무엇보다', '빼거나 따라서'), (r'핵심은|포인트는', '결론 문장을 바로'),
    (r'만들어냅니다|이끌어냅니다|만들어낸다|이끌어낸다', '~을 만듦, ~을 견인'),
    (r'하겠습니다', '실행 과제와 일정으로 마무리 (기획서 본문)'),
    (r'왜 [^?\n]{1,30}\?', '평서문'),
]
SPELL = {'폭팔': '폭발', '구척': '구축', '성대적': '상대적', '역활': '역할', '높음편': '높은 편',
         '설정되있': '설정되어 있', '펜데믹': '팬데믹', '컨텐츠': '콘텐츠'}
SYMBOLS = [(r'[—–]', '줄표'), (r'…', '말줄임표'), (r'!(?![A-Z$]*\d)', '느낌표'),
           (r'[\U0001F300-\U0001FAFF☀-➿]', '이모지'),
           (r'["“][^"”\n]{1,12}["”]', '따옴표 강조 (인용이면 무시)')]
VERBS = ['구축', '극대화', '정립', '재정립', '도출', '수립', '접목', '표준화', '고도화', '체계화', '확보', '견인', '달성', '전개']

def units(path):
    p = Path(path); ext = p.suffix.lower()
    if ext in ('.md', '.txt'):
        yield p.name, p.read_text(encoding='utf-8', errors='ignore'); return
    z = zipfile.ZipFile(p)
    def xtext(xml, tag):
        return '\n'.join(html.unescape(t) for t in re.findall(rf'<{tag}[^>]*>([^<]*)</{tag}>', xml))
    if ext == '.docx':
        xml = z.read('word/document.xml').decode('utf-8')
        xml = re.sub(r'</w:p>', '</w:p>\n', xml)
        yield '본문', xtext(xml, 'w:t')
    elif ext == '.pptx':
        names = sorted((n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)),
                       key=lambda n: int(re.findall(r'\d+', n)[-1]))
        for n in names:
            yield f'슬라이드 {re.findall(r"\d+", n)[-1]}', xtext(z.read(n).decode('utf-8'), 'a:t')
    elif ext == '.xlsx':
        import openpyxl
        wb = openpyxl.load_workbook(p, read_only=True)
        for ws in wb.worksheets:
            vals = [str(v) for row in ws.iter_rows(values_only=True) for v in row
                    if isinstance(v, str) and not v.startswith('=')]
            yield f'시트 {ws.title}', '\n'.join(vals)
    else:
        raise SystemExit(f'지원하지 않는 형식: {path}')

def ctx(text, m):
    a, b = max(0, m.start() - 15), min(len(text), m.end() + 15)
    return text[a:b].replace('\n', ' ')

def check(path):
    out = []
    for unit, text in units(path):
        for pat, alt in BANNED:
            for m in re.finditer(pat, text):
                out.append(f'{path} | {unit} | 금지표현 "{m.group(0)}" → {alt} | …{ctx(text, m)}…')
        for bad, good in SPELL.items():
            for m in re.finditer(bad, text):
                out.append(f'{path} | {unit} | 맞춤법 "{bad}" → {good} | …{ctx(text, m)}…')
        for pat, name in SYMBOLS:
            for m in re.finditer(pat, text):
                out.append(f'{path} | {unit} | 기호 {name} "{m.group(0)}" | …{ctx(text, m)}…')
        cnt = Counter({v: len(re.findall(v, text)) for v in VERBS})
        for v, n in cnt.items():
            if n > 3:
                out.append(f'{path} | {unit} | 반복 "{v}" {n}회 (3회 이하)')
        if re.search(r'(임|함|음|필요)\s*$', text, re.M) and re.search(r'습니다\s*$', text, re.M):
            out.append(f'{path} | {unit} | 종결 혼용: 개조식(~임/~함)과 ~습니다가 섞임')
    return out

def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(2)
    issues = [i for f in sys.argv[1:] for i in check(f)]
    for i in issues: print(i)
    print(f'점검 완료: {len(issues)}건')
    sys.exit(1 if issues else 0)

if __name__ == '__main__':
    main()
