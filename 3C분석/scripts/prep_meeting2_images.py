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
fit("hansik/gpt_center_kitchen_v2_user.webp", "h_hall.jpg", 4.5 / 2.55)  # 사용자가 GPT로 생성한 한식 콘셉트 시안(12-25): 센터 주방, 대형 후드, 솥 2개와 철판
fit("hansik/canva_center_kitchen_user.webp", "h_center.jpg", 1.45 / 1.3)  # 센터 주방 시안, 위쪽을 자르지 않고 작은 칸에 배치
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
# 양식 콘셉트 장. 사용자가 AI 시안 원본을 yangsik/ai_scene_user.* 로 올리면 y_scene.jpg가 생기고,
# build_meeting2_deck.js가 큰 그림 1(시안) + 작은 그림 2(1차 보고 사진) 배치로 바꿈. 없으면 1차 보고 사진 2장을 나란히 둠
PIZZA, TABLE, LAYOUT = "yangsik/user_detroit_pizza_1차보고.jpg", "yangsik/user_pizza_pasta_table_1차보고.jpg", "yangsik/layout_open_kitchen.png"
scene = next((f"yangsik/ai_scene_user.{e}" for e in ("webp", "png", "jpg", "jpeg") if os.path.exists(os.path.join(B, f"yangsik/ai_scene_user.{e}"))), None)
if os.path.exists(os.path.join(OUT, "y_scene.jpg")): os.remove(os.path.join(OUT, "y_scene.jpg"))
if scene: fit(scene, "y_scene.jpg", 4.5 / 2.3)   # 12-25 최종 콘셉트 시안(16:9)은 큰 그림 한 장
fit(TABLE, "y_table.jpg", 4.5 / 2.3, (0, 245, 554, 528))   # 시안이 없을 때 큰 그림: 사각 피자가 가운데 오게 자름
fit(TABLE, "y_table_s.jpg", 1.44 / 1.04); fit(PIZZA, "y_pizza_s.jpg", 1.44 / 1.04, (0, 380, 1000, 1000))
fit("yangsik/texasroadhouse_jamsil_interior_1.jpg", "y_space.jpg", 4.5 / 2.3)   # 콘셉트 장 큰 그림: 미국식 패밀리레스토랑 공간 참고(12-24 사용자 지시로 피자 사진에서 교체)
fit(LAYOUT, "y_layout.jpg", 2.0 / 2.39, (50, 80, 930, 1132))   # 공간과 상권 장 배치 개념도(scripts/draw_yangsik_layout.py)
# 한식 제안 4종 카드 사진 (보도, 공공 관광 사진)
for src, name in [
    ("hansik_hot/kimchi_dodam_hyehwa_visitkorea.jpg", "k_kimchi.jpg"), ("hansik_hot/namgyeong_gondre_makguksu_naverplace.jpg", "k_makguksu.jpg"),
    ("hansik_hot/sundae_cheongwaok_sundaeguk_esquire.png", "k_sundae.jpg"), ("hansik_hot/gamja_ojuninae_gamjatang_polle.jpg", "k_gamja.jpg"),
]:
    fit(src, name, 2.34 / 1.1)
print(sorted(os.listdir(OUT)))
