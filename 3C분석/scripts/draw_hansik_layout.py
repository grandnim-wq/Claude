"""신규 한식 1호점 ㄱ자 주방 배치 개념도. 9m x 11m(약 30평) 가정, 홀주방 3평, 백주방 5평(2026-12-24 사용자 지시).
실행: python3 draw_hansik_layout.py  → 20261224/images/hansik/layout_L_kitchen.png"""
import os, subprocess
from PIL import Image, ImageDraw, ImageFont
f = subprocess.run(['fc-match', '-f', '%{file}', ':lang=ko'], capture_output=True, text=True).stdout
F = lambda s: ImageFont.truetype(f, s)
S = 80; W, H = 9, 11; M = 90
im = Image.new('RGB', (W * S + M * 2 + 340, H * S + M * 2), 'white'); d = ImageDraw.Draw(im)
def R(x, y, w, h, fill, ol='black', wd=2): d.rectangle([M + x * S, M + y * S, M + (x + w) * S, M + (y + h) * S], fill=fill, outline=ol, width=wd)
def T(x, y, t, s=20, c='black'): d.text((M + x * S, M + y * S), t, font=F(s), fill=c, anchor='mm')
R(0, 0, W, H, '#FAFAFA', 'black', 4)
BW, BH = 5.5, 3.0   # 백주방 16.5㎡ = 5평
KW, KH = 2.2, 4.5   # 홀주방 9.9㎡ = 3평
R(0, 0, BW, BH, '#D9E2F3'); T(BW / 2, 1.2, '백주방 5평', 22, '#1F3864'); T(BW / 2, 1.75, '육수, 고기 삶기, 반찬, 밥, 설거지, 보관', 16, '#1F3864')
R(0, BH, KW, KH, '#FFF2CC'); T(KW / 2, BH + 1.5, '홀주방 3평', 20, '#C00000')
for i, t in enumerate(['솥 2, 도마', '뚝배기 화구', '철판']): T(KW / 2, BH + 2.1 + i * 0.42, t, 16)
d.line([M + 0.4 * S, M + BH * S, M + 1.8 * S, M + BH * S], fill='#C00000', width=8); T(KW / 2, BH + 0.35, '가림막 출입구', 14, '#C00000')
R(KW, BH, 0.6, KH + 0.6, '#8B5A2B'); R(0, BH + KH, KW + 0.6, 0.6, '#8B5A2B')
n1 = 0
y = BH + 0.2
while y + 0.4 <= BH + KH + 0.5:
    d.ellipse([M + (KW + 0.8) * S, M + y * S, M + (KW + 1.2) * S, M + (y + 0.4) * S], fill='#595959'); y += 0.62; n1 += 1
n2 = 0
x = 0.25
while x + 0.4 <= KW + 0.5:
    d.ellipse([M + x * S, M + (BH + KH + 0.8) * S, M + (x + 0.4) * S, M + (BH + KH + 1.2) * S], fill='#595959'); x += 0.62; n2 += 1
T(KW + 1.9, BH + 2.0, '닷지', 16, '#8B5A2B'); T(KW + 1.9, BH + 2.4, '카운터', 16, '#8B5A2B'); T(KW + 1.9, BH + 2.8, f'1인 {n1 + n2}석', 16, '#8B5A2B')
t4 = t2 = 0
def tb(x, y, w=1.2, h=0.8, n='4'):
    global t4, t2
    R(x, y, w, h, '#E2EFDA'); T(x + w / 2, y + h / 2, n + '인', 16)
    if n == '4': t4 += 1
    else: t2 += 1
for y in (3.6, 5.1, 6.6, 8.1, 9.6): tb(5.2, y); tb(7.2, y)
tb(6.0, 1.1); tb(7.5, 1.1)
for x in (2.2, 3.4): tb(x, 9.7, 0.8, 0.7, '2')
d.line([M + 0.3 * S, M + H * S, M + 1.7 * S, M + H * S], fill='white', width=8); d.line([M + 0.3 * S, M + H * S, M + 1.7 * S, M + H * S], fill='#C00000', width=3)
T(1.0, H + 0.35, '입구', 20, '#C00000')
d.line([M + 1.0 * S, M + (H - 0.1) * S, M + 1.0 * S, M + 9.6 * S], fill='#C00000', width=3)
d.polygon([(M + 1.0 * S - 8, M + 9.7 * S), (M + 1.0 * S + 8, M + 9.7 * S), (M + 1.0 * S, M + 9.45 * S)], fill='#C00000')
T(4.5, -0.6, 'ㄱ자 주방 배치 개념도 (9m × 11m, 약 30평, 가정)', 24)
tot = n1 + n2 + t4 * 4 + t2 * 2
x0 = M + W * S + 30; y0 = M + 20
rows = [('#FFF2CC', '홀주방 3평 (2.2m × 4.5m)'), ('#D9E2F3', '백주방 5평 (5.5m × 3.0m)'), ('#8B5A2B', f'닷지 카운터 {n1 + n2}석'),
        ('#E2EFDA', f'4인 {t4}개, 2인 {t2}개 = {t4 * 4 + t2 * 2}석'), (None, f'합계 {tot}석 (개념, 가정)'), (None, '주방 8평, 홀 약 22평'), (None, ''),
        (None, '들어서면 정면에'), (None, '솥과 도마가 보임'), (None, ''), (None, '홀주방 뒤 가림막으로'), (None, '백주방 직결'), (None, ''),
        (None, '통로, 화장실, 대기석을'), (None, '빼면 50석 안팎')]
for i, (c, t) in enumerate(rows):
    if c: d.rectangle([x0, y0 + i * 38, x0 + 24, y0 + i * 38 + 24], fill=c, outline='black')
    d.text((x0 + (34 if c else 0), y0 + i * 38), t, font=F(18), fill='black')
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '20261224', 'images', 'hansik', 'layout_L_kitchen.png')
im.save(out); print(n1 + n2, t4, t2, tot)
