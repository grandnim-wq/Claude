"""신규 한식 1호점 센터 주방 배치 개념도. 9m x 11m(약 30평) 가정, 홀주방 3평(가운데 섬), 백주방 5평(뒤), 입구 전면 중앙(2026-12-24 사용자 지시).
실행: python3 draw_hansik_layout_center.py  → 20261224/images/hansik/layout_center_kitchen.png"""
import os, subprocess
from PIL import Image, ImageDraw, ImageFont
f = subprocess.run(['fc-match', '-f', '%{file}', ':lang=ko'], capture_output=True, text=True).stdout
F = lambda s: ImageFont.truetype(f, s)
S = 80; W, H = 9, 11; M = 90
im = Image.new('RGB', (W * S + M * 2 + 380, H * S + M * 2), 'white'); d = ImageDraw.Draw(im)
P = lambda x, y: (M + x * S, M + y * S)
def R(x, y, w, h, fill, ol='black', wd=2): d.rectangle([*P(x, y), *P(x + w, y + h)], fill=fill, outline=ol, width=wd)
def T(x, y, t, s=18, c='black'): d.text(P(x, y), t, font=F(s), fill=c, anchor='mm')
def door(x1, y1, x2, y2, label, lx, ly):
    d.line([*P(x1, y1), *P(x2, y2)], fill='white', width=9); d.line([*P(x1, y1), *P(x2, y2)], fill='#C00000', width=4); T(lx, ly, label, 14, '#C00000')
def arrow(x1, y1, x2, y2):
    d.line([*P(x1, y1), *P(x2, y2)], fill='#C00000', width=3)
    import math
    a = math.atan2(y2 - y1, x2 - x1); px, py = P(x2, y2)
    d.polygon([(px, py), (px - 14 * math.cos(a - 0.45), py - 14 * math.sin(a - 0.45)), (px - 14 * math.cos(a + 0.45), py - 14 * math.sin(a + 0.45))], fill='#C00000')
R(0, 0, W, H, '#FAFAFA', 'black', 4)
# 뒤쪽: 창고, 백주방 5평, 퇴식·서비스
R(0, 0, 1.75, 3.0, '#EDEDED'); T(0.875, 1.3, '창고', 17); T(0.875, 1.75, '직원', 15)
R(1.75, 0, 5.5, 3.0, '#D9E2F3'); T(4.5, 1.0, '백주방 5평 (5.5m × 3.0m)', 21, '#1F3864'); T(4.5, 1.55, '육수, 고기 삶기, 반찬, 밥, 설거지, 보관', 16, '#1F3864')
R(7.25, 0, 1.75, 3.0, '#F2F2F2'); T(8.125, 1.2, '퇴식', 17); T(8.125, 1.65, '서비스', 15); T(8.125, 2.05, '스테이션', 15)
# 가운데 섬: 홀주방 3평
KX, KY, KW, KH = 2.85, 3.0, 3.3, 3.0
R(KX, KY, KW, KH, '#FFF2CC'); T(4.5, 3.75, '홀주방 3평 (3.3m × 3.0m)', 19, '#C00000')
for i, t in enumerate(['솥 2', '도마', '화구', '철판']):
    R(3.05 + i * 0.75, 4.75, 0.65, 0.65, '#FFFFFF'); T(3.375 + i * 0.75, 5.075, t, 14)
T(4.5, 4.3, '뒤 벽 : 가림막 출입구, 냉장 쇼케이스', 14)
# ㄷ자 닷지 카운터 (뒤쪽 0.8m는 통로로 비움)
C = '#8B5A2B'
R(KX - 0.6, 3.8, 0.6, 2.8, C); R(KX + KW, 3.8, 0.6, 2.8, C); R(KX - 0.6, 6.0, KW + 1.2, 0.6, C)
n = 0
for i in range(4):
    for x in (1.55, 7.05): d.ellipse([*P(x, 4.0 + i * 0.62), *P(x + 0.4, 4.4 + i * 0.62)], fill='#595959'); n += 1
for i in range(7): d.ellipse([*P(2.35 + i * 0.65, 6.8), *P(2.75 + i * 0.65, 7.2)], fill='#595959'); n += 1
T(4.5, 6.3, f'ㄷ자 닷지 카운터 1인 {n}석', 15, 'white')
# 출입 통로 3곳
door(3.9, 3.0, 5.1, 3.0, '① 백주방 ↔ 홀주방 (가림막)', 4.5, 3.25)
door(KX, 3.05, KX, 3.75, '', 0, 0); door(KX + KW, 3.05, KX + KW, 3.75, '', 0, 0)
T(2.3, 3.4, '②', 20, '#C00000'); T(6.7, 3.4, '②', 20, '#C00000')
arrow(3.3, 3.4, 1.9, 3.4); arrow(5.7, 3.4, 7.1, 3.4)
door(7.25, 2.1, 7.25, 2.9, '', 0, 0); T(7.0, 2.5, '③', 20, '#C00000'); arrow(6.6, 2.5, 7.8, 2.5); arrow(8.125, 2.5, 8.125, 3.5)
# 좌석
t4 = t2 = 0
def tb(x, y, w, h, k):
    global t4, t2
    R(x, y, w, h, '#E2EFDA'); T(x + w / 2, y + h / 2, f'{k}인', 15)
    if k == 4: t4 += 1
    else: t2 += 1
for y in (3.9, 5.0, 6.1, 7.2): tb(0.1, y, 0.7, 0.7, 2); tb(8.2, y, 0.7, 0.7, 2)
for x in (0.5, 2.2, 5.6, 7.3):
    for y in (8.5, 9.9): tb(x, y, 1.2, 0.8, 4)
# 전면 유리와 중앙 입구
d.line([*P(0.05, H), *P(W - 0.05, H)], fill='#00A0E0', width=9)
d.line([*P(3.8, H), *P(5.2, H)], fill='white', width=9); d.line([*P(3.8, H), *P(5.2, H)], fill='#C00000', width=3)
T(4.5, H + 0.35, '입구 (전면 중앙)', 20, '#C00000'); T(1.8, H + 0.35, '전면 유리', 16, '#0070C0'); T(7.2, H + 0.35, '전면 유리', 16, '#0070C0')
arrow(4.5, H - 0.1, 4.5, 7.5)
T(4.5, -0.6, '센터 주방 배치 개념도 (9m × 11m, 약 30평, 가정)', 24)
tot = n + t4 * 4 + t2 * 2
x0 = M + W * S + 30; y0 = M + 10
rows = [('#FFF2CC', '홀주방 3평 (가운데 섬)'), ('#D9E2F3', '백주방 5평 (뒤쪽 가운데)'), (C, f'ㄷ자 닷지 카운터 {n}석'), ('#E2EFDA', f'4인 {t4}개, 2인 {t2}개'),
        (None, f'합계 {tot}석 (개념, 가정)'), (None, '통로, 대기석을 빼면 50석 안팎'), (None, ''),
        (None, '출입 통로 3곳'), (None, '① 백주방 ↔ 홀주방'), (None, '    가림막 출입구'), (None, '② 홀주방 → 홀'), (None, '    카운터 뒤쪽 양옆 0.8m'), (None, '③ 백주방 → 홀'), (None, '    퇴식·서비스 스테이션 문'), (None, ''),
        (None, '입구에서 정면으로'), (None, '솥과 도마가 보임'), (None, '전면 유리로 밖에서도 보임')]
for i, (c, t) in enumerate(rows):
    if c: d.rectangle([x0, y0 + i * 38, x0 + 24, y0 + i * 38 + 24], fill=c, outline='black')
    d.text((x0 + (34 if c else 0), y0 + i * 38), t, font=F(18), fill='#C00000' if t.startswith('출입') else 'black')
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '20261224', 'images', 'hansik', 'layout_center_kitchen.png')
im.save(out); print(n, t4, t2, tot)
