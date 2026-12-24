"""2차 보고 덱에 넣을 그림을 칸 비율에 맞게 잘라 20261224/images/deck/ 에 저장.
실행: python3 prep_meeting2_images.py  (build_meeting2_deck.js 보다 먼저)"""
import os
from PIL import Image
B = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "20261224", "images")
OUT = os.path.join(B, "deck"); os.makedirs(OUT, exist_ok=True)

def fit(src, name, ratio, box=None, maxw=1400):
    im = Image.open(os.path.join(B, src)).convert("RGBA")
    bg = Image.new("RGBA", im.size, "white"); bg.alpha_composite(im); im = bg.convert("RGB")
    if box: im = im.crop(box)
    w, h = im.size
    if w / h > ratio:
        nw = int(h * ratio); x = (w - nw) // 2; im = im.crop((x, 0, x + nw, h))
    else:
        nh = int(w / ratio); y = (h - nh) // 2; im = im.crop((0, y, w, y + nh))
    if im.size[0] > maxw: im = im.resize((maxw, int(maxw / ratio)))
    im.save(os.path.join(OUT, name), quality=88)

# 한식: 사용자 제공 공간 비교 PDF 2쪽(창희옥 시안)에서 추출한 그림을 칸별로 자름
fit("hansik/canva_center_kitchen_user.webp", "h_hall.jpg", 4.5 / 2.55, (130, 300, 1470, 903))  # 사용자가 올린 센터 주방 시안(12-24 확정). 위에 걸린 식자재는 난잡하다는 지적으로 잘라 냄
fit("hansik/gpt-000.png", "h_door.jpg", 1.45 / 1.3, (0, 553, 322, 960))
fit("hansik/gpt-000.png", "h_seat.jpg", 1.45 / 1.3, (328, 553, 642, 960))
fit("hansik/gpt-000.png", "h_table.jpg", 1.45 / 1.3, (648, 553, 960, 960))
# 양식
R = 2.35 / 1.25
for src, name in [
    ("yangsik/cozyhouse_exterior_1.png", "y_cozy1.jpg"), ("yangsik/cozyhouse_waiting_1.png", "y_cozy2.jpg"),
    ("yangsik/godeat_asantangjeong_1.jpg", "y_god1.jpg"), ("yangsik/godeat_asantangjeong_2.jpg", "y_god2.jpg"),
    ("yangsik/bikkuri_store_1.jpg", "y_bik1.jpg"), ("yangsik/bikkuri_menu_2.png", "y_bik2.jpg"),
    ("yangsik/saizeriya_interior_1.jpg", "y_sai1.jpg"), ("yangsik/saizeriya_menu_4.jpg", "y_sai2.jpg"),
]:
    fit(src, name, R)
# 한식 제안 4종 카드 사진 (보도, 공공 관광 사진)
for src, name in [
    ("hansik_hot/kimchi_dodam_hyehwa_visitkorea.jpg", "k_kimchi.jpg"), ("hansik_hot/namgyeong_gondre_makguksu_naverplace.jpg", "k_makguksu.jpg"),
    ("hansik_hot/sundae_cheongwaok_sundaeguk_esquire.png", "k_sundae.jpg"), ("hansik_hot/gamja_sindonggung_ppyeo_sutbulgui_sidae.jpg", "k_gamja.jpg"),
]:
    fit(src, name, 2.34 / 1.1)
print(sorted(os.listdir(OUT)))
