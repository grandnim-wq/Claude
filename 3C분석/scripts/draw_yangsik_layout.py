"""신규 양식 1호점 오픈 주방 배치 개념도. 10m x 12m(약 36평) 가정. 입구 정면에 오븐과 피자 스테이션, 그 앞 카운터 좌석,
양옆과 전면 창가에 가족석(2026-12-22 사용자 제안: Pizza 4P's식 오픈 주방, 고베 스테이크식 카운터 좌석). 면적과 좌석 수는 개념, 가정.
실행: python3 draw_yangsik_layout.py  → 20261224/images/yangsik/layout_open_kitchen.png"""
import os, subprocess, math
from PIL import Image, ImageDraw, ImageFont
f = subprocess.run(['fc-match', '-f', '%{file}', ':lang=ko'], capture_output=True, text=True).stdout
F = lambda s: ImageFont.truetype(f, s)
S = 80; W, H = 10, 12; M = 90
im = Image.new('RGB', (W * S + M * 2 + 400, H * S + M * 2), 'white'); d = ImageDraw.Draw(im)
P = lambda x, y: (M + x * S, M + y * S)
def R(x, y, w, h, fill, ol='black', wd=2): d.rectangle([*P(x, y), *P(x + w, y + h)], fill=fill, outline=ol, width=wd)
def T(x, y, t, s=18, c='black'): d.text(P(x, y), t, font=F(s), fill=c, anchor='mm')
def arrow(x1, y1, x2, y2):
    d.line([*P(x1, y1), *P(x2, y2)], fill='#C00000', width=3)
    a = math.atan2(y2 - y1, x2 - x1); px, py = P(x2, y2)
    d.polygon([(px, py), (px - 14 * math.cos(a - 0.45), py - 14 * math.sin(a - 0.45)), (px - 14 * math.cos(a + 0.45), py - 14 * math.sin(a + 0.45))], fill='#C00000')
R(0, 0, W, H, '#FAFAFA', 'black', 4)
# 뒤쪽: 백주방, 창고
R(0, 0, 7.0, 2.4, '#D9E2F3'); T(3.5, 0.8, '백주방', 44, '#1F3864'); T(3.5, 1.6, '도우 발효·1차 굽기, 소스, 설거지', 24, '#1F3864')
R(7.0, 0, 3.0, 2.4, '#EDEDED'); T(8.5, 1.2, '창고', 34)
# 오픈 주방 라인
KX, KY, KW, KH = 1.5, 2.4, 7.0, 1.9
R(KX, KY, KW, KH, '#FFF2CC'); T(KX + KW / 2, 2.78, '오픈 주방 : 주문 뒤 4분', 40, '#C00000')
for i, t in enumerate(['오븐', '사각 팬', '철판', '파스타', '담기']):
    R(KX + 0.2 + i * 1.34, 3.25, 1.22, 0.85, '#FFFFFF'); T(KX + 0.81 + i * 1.34, 3.675, t, 26)
# 카운터 좌석
C = '#8B5A2B'
R(KX - 0.3, KY + KH, KW + 0.6, 0.6, C)
n = 0
for i in range(10): d.ellipse([*P(KX - 0.1 + i * 0.74, 5.05), *P(KX + 0.3 + i * 0.74, 5.45)], fill='#595959'); n += 1
T(KX + KW / 2, KY + KH + 0.3, f'주방 앞 카운터 좌석 {n}석', 32, 'white')
# 좌석
b4 = t2 = 0
def tb(x, y, w, h, k, fill='#E2EFDA'):
    global b4, t2
    R(x, y, w, h, fill); T(x + w / 2, y + h / 2, f'{k}인', 28)
    if k == 4: b4 += 1
    else: t2 += 1
for y in (6.1, 7.6, 9.1, 10.6): tb(0.15, y, 1.5, 1.0, 4, '#F8CBAD'); tb(8.35, y, 1.5, 1.0, 4, '#F8CBAD')   # 벽쪽 부스 가족석
for x in (2.6, 6.2):
    for y in (6.6, 8.2): tb(x, y, 1.2, 0.8, 4)
for x in (2.5, 6.6): tb(x, 10.3, 0.9, 0.8, 2)
# 전면 유리와 입구
d.line([*P(0.05, H), *P(W - 0.05, H)], fill='#00A0E0', width=9)
d.line([*P(4.3, H), *P(5.7, H)], fill='white', width=9); d.line([*P(4.3, H), *P(5.7, H)], fill='#C00000', width=3)
T(5.0, H + 0.45, '입구', 40, '#C00000'); T(2.0, H + 0.45, '전면 유리', 28, '#0070C0'); T(8.0, H + 0.45, '전면 유리', 28, '#0070C0')
arrow(5.0, H - 0.15, 5.0, 5.75)
T(5.0, -0.6, '오픈 주방 배치 개념도 (10m × 12m, 약 36평, 가정)', 30)
tot = n + b4 * 4 + t2 * 2
lx = W + 0.5
def leg(y, col, t):
    d.rectangle([*P(lx, y - 0.15), *P(lx + 0.3, y + 0.15)], fill=col, outline='black'); d.text(P(lx + 0.45, y), t, font=F(17), fill='black', anchor='lm')
leg(0.3, '#FFF2CC', '오픈 주방 (입구 정면)'); leg(0.8, '#D9E2F3', '백주방 (뒤쪽)'); leg(1.3, C, f'카운터 좌석 {n}석')
leg(1.8, '#F8CBAD', '벽쪽 부스 가족석 4인 8개'); leg(2.3, '#E2EFDA', f'4인 {b4 - 8}개, 2인 {t2}개')
for i, (t, c) in enumerate([(f'합계 {tot}석 (개념, 가정)', 'black'), ('', 'black'), ('보이는 장면', '#C00000'), ('① 입구 정면에 오븐과 사각 팬', 'black'),
                            ('② 카운터에서 피자를 꺼내', 'black'), ('    자르는 순간이 눈앞에 보임', 'black'), ('③ 가족석에서도 주방이 보임', 'black'), ('', 'black'),
                            ('평일 : 카운터와 2인석 (1~2인)', 'black'), ('주말 : 부스와 4인석 (가족)', 'black')]):
    d.text(P(lx, 3.0 + i * 0.48), t, font=F(17), fill=c, anchor='lm')
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '20261224', 'images', 'yangsik', 'layout_open_kitchen.png')
im.save(out); print(out, tot)
