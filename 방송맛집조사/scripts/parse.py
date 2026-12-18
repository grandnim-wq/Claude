import re, glob, os, json, sys
D = sys.argv[1]
PROG = {
 '원자료_01':'SBS 생방송투데이','공식_01':'SBS 생방송투데이',
 '원자료_02':'KBS 생생정보','공식_02':'KBS 생생정보',
 '원자료_03':'MBC 생방송오늘저녁','공식_03':'MBC 생방송오늘저녁',
 '원자료_04':'SBS 생활의달인','공식_04':'SBS 생활의달인',
 '원자료_05':'MBN 전현무계획','공식_05':'MBN 전현무계획',
 '원자료_06':'tvN 줄서는식당','원자료_07':'맛있는녀석들','공식_07':'맛있는녀석들',
 '원자료_08':'기타 방송(수요미식회, 3대천왕, 백반기행 등)','원자료_09':'유튜브 맛집',
 '원자료_10':'우슐랭(우체국 추천 맛집)','원자료_11':'백년가게·오래가게','원자료_12':'미쉐린 가이드',
}
def clean(s):
    s = s.replace('**','').strip()
    s = s.replace('<br>',' / ')
    return s
def cells(line):
    line=line.strip()
    if line.startswith('|'): line=line[1:]
    if line.endswith('|'): line=line[:-1]
    return [clean(c) for c in re.split(r'(?<!\\)\|', line)]
out={'tables':[]}
for f in sorted(glob.glob(os.path.join(D,'*.md'))):
    base=os.path.basename(f)
    key=base[:base.find('_',4)] if base.startswith(('원자료','공식')) else base
    key='_'.join(base.split('_')[:2])
    if key not in PROG: continue
    h2=h3=''
    lines=open(f,encoding='utf-8').read().split('\n')
    i=0
    while i<len(lines):
        L=lines[i]
        if L.startswith('## '): h2=clean(L[3:]); h3=''
        elif L.startswith('### '): h3=clean(L[4:])
        if L.strip().startswith('|') and i+1<len(lines) and re.match(r'^\s*\|\s*:?-{2,}',lines[i+1]):
            hdr=cells(L); rows=[]; j=i+2
            while j<len(lines) and lines[j].strip().startswith('|'):
                rows.append(cells(lines[j])); j+=1
            out['tables'].append({'file':base,'key':key,'program':PROG[key],'h2':h2,'h3':h3,'header':hdr,'rows':rows})
            i=j; continue
        i+=1
json.dump(out,open(sys.argv[2],'w',encoding='utf-8'),ensure_ascii=False)
print(len(out['tables']))
