"""신규 한식 1호점 ㄱ자 주방 배치 개념도. 9m x 11m(약 30평) 가정, 홀주방 3평, 백주방 5평, 입구 중앙, 닷지 카운터는 창 앞까지(2026-12-24 사용자 지시).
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
BW, BH = 5.0, 3.3   # 백주방 16.5㎡ = 5평
KW, KY = 1.3, 3.3   # 홀주방 1.3m x 7.7m = 10.0㎡ = 약 3평, 창까지 이어짐
KH = H - KY
R(0, 0, BW, BH, '#D9E2F3'); T(BW / 2, 1.35, '백주방 5평', 22, '#1F3864'); T(BW / 2, 1.9, '육수, 고기 삶기, 반찬, 밥, 설거지, 보관', 16, '#1F3864')
R(0, KY, KW, KH, '#FFF2CC')
for i, t in enumerate(['홀주방', '3평', '', '솥 2', '도마', '화구', '철판']): T(KW / 2, KY + 1.6 + i * 0.5, t, 17 if i > 1 else 19, '#C00000' if i < 2 else 'black')
d.line([M + 0.15 * S, M + KY * S, M + 1.15 * S, M + KY * S], fill='#C00000', width=8); T(KW / 2, KY + 0.35, '가림막', 14, '#C00000')
R(KW, KY, 0.6, KH, '#8B5A2B')   # 닷지 카운터, 창 앞까지
n1 = 0
y = KY + 0.25
while y + 0.4 <= H - 0.15:
    d.ellipse([M + (KW + 0.8) * S, M + y * S, M + (KW + 1.2) * S, M + (y + 0.4) * S], fill='#595959'); y += 0.62; n1 += 1
n2 = 0
T(KW + 1.95, KY + 3.2, '닷지', 16, '#8B5A2B'); T(KW + 1.95, KY + 3.6, '카운터', 16, '#8B5A2B'); T(KW + 1.95, KY + 4.0, f'1인 {n1}석', 16, '#8B5A2B')
t4 = t2 = 0
def tb(x, y, w=1.2, h=0.8, n='4'):
    global t4, t2
    R(x, y, w, h, '#E2EFDA'); T(x + w / 2, y + h / 2, n + '인', 16)
    if n == '4': t4 += 1
    else: t2 += 1
for y in (3.8, 5.3, 6.8, 8.3, 9.8): tb(5.7, y); tb(7.5, y)
tb(5.7, 1.2); tb(7.5, 1.2)
# 전면: 왼쪽 창(밖에서 주방이 보임), 중앙 입구
d.line([M + 0.05 * S, M + H * S, M + 3.3 * S, M + H * S], fill='#00A0E0', width=9)
T(1.65, H + 0.35, '창 (밖에서 주방이 보임)', 17, '#0070C0')
d.line([M + 3.8 * S, M + H * S, M + 5.2 * S, M + H * S], fill='white', width=9); d.line([M + 3.8 * S, M + H * S, M + 5.2 * S, M + H * S], fill='#C00000', width=3)
T(4.5, H + 0.35, '입구 (중앙)', 20, '#C00000')
d.line([M + 4.5 * S, M + (H - 0.1) * S, M + 4.5 * S, M + 9.2 * S], fill='#C00000', width=3)
d.polygon([(M + 4.5 * S - 8, M + 9.3 * S), (M + 4.5 * S + 8, M + 9.3 * S), (M + 4.5 * S, M + 9.05 * S)], fill='#C00000')
T(4.5, -0.6, 'ㄱ자 주방 배치 개념도 (9m × 11m, 약 30평, 가정)', 24)
tot = n1 + n2 + t4 * 4 + t2 * 2
x0 = M + W * S + 30; y0 = M + 20
rows = [('#FFF2CC', '홀주방 약 3평 (1.3m × 7.7m)'), ('#D9E2F3', '백주방 5평 (5.0m × 3.3m)'), ('#8B5A2B', f'닷지 카운터 {n1}석 (창 앞까지)'),
        ('#E2EFDA', f'4인 {t4}개 = {t4 * 4}석'), (None, f'합계 {tot}석 (개념, 가정)'), (None, '주방 8평, 홀 약 22평'), (None, ''),
        (None, '입구는 전면 중앙'), (None, '창 너머로 밖에서'), (None, '솥과 도마가 보임'), (None, ''), (None, '홀주방 뒤 가림막으로'), (None, '백주방 직결'), (None, ''),
        (None, '통로, 화장실, 대기석을'), (None, '빼면 50석 안팎')]
for i, (c, t) in enumerate(rows):
    if c: d.rectangle([x0, y0 + i * 38, x0 + 24, y0 + i * 38 + 24], fill=c, outline='black')
    d.text((x0 + (34 if c else 0), y0 + i * 38), t, font=F(18), fill='black')
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '20261224', 'images', 'hansik', 'layout_L_kitchen.png')
im.save(out); print(n1, t4, t2, tot)
