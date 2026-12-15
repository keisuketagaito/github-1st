"""概要書の写真・図を案件フォルダ「写真/」へ用意する（会社HP・サービスサイトの公開画像を RGB の JPG/PNG に変換）。

使い方：MA_WORK=<作業フォルダ> python prep_photos.py   （入力：$MA_WORK/web/img、出力：./写真/）
人物が識別できる写真（代表者・研究会の集合写真・顧客の車両）は使わない。
"""
import os
from PIL import Image

S = os.environ.get('MA_WORK', '.')
SRC = f'{S}/web/img'
DST = os.path.join(os.path.dirname(os.path.abspath(__file__)), '写真')
os.makedirs(DST, exist_ok=True)
# 出力名: (入力名, 形式)  ※図（線画・地図）はPNGのまま、写真はJPG
PICK = {
    'hero_ship.jpg': ('lts_img-1.png', 'JPEG'),            # コンテナ船（俯瞰）
    'port_trucks.jpg': ('lts_bg-s-1-scaled.png', 'JPEG'),  # 港のコンテナ船とトラック
    'warehouse.jpg': ('lts_bg-s2-scaled.png', 'JPEG'),     # 倉庫
    'yard.jpg': ('lts_bg-s4-scaled.png', 'JPEG'),          # コンテナヤード
    'depot_map.png': ('lts2_img4-1024x506.png', 'PNG'),    # 提携デポ4拠点の地図
    'icd_flow.png': ('lts2_img3-1024x642.png', 'PNG'),     # ICD中継ターミナルの図
    'cru_flow.png': ('lts2_img2-1024x556.png', 'PNG'),     # コンテナラウンドユースの図
    'relay_flow.png': ('lts2_img1-1024x563.png', 'PNG'),   # 中継輸送の図
    'logimane_mv.jpg': ('lm_mv-1-1024x500.png', 'JPEG'),   # ロジマネ メインビジュアル
    'logimane_62.png': ('lm_pic.png', 'PNG'),              # 工数62%削減（サービスサイトの図）
    'logimane_screen.png': ('lm_pic1.png', 'PNG'),         # ロジマネ画面（配車カレンダー）
    'kaikon_ui.png': ('km_mv_img.png', 'PNG'),             # 海コンマッチング画面
    'kaikon_search.png': ('km_sec04_01-1024x768.png', 'PNG'),
    'container_iso.png': ('km_sec01_01.png', 'PNG'),       # コンテナヤードのイラスト
}
for out, (src, fmt) in PICK.items():
    im = Image.open(os.path.join(SRC, src))
    if im.mode in ('RGBA', 'P', 'LA'):
        im = im.convert('RGBA')
        bg = Image.new('RGBA', im.size, (255, 255, 255, 255))
        bg.alpha_composite(im)
        im = bg
    im = im.convert('RGB')
    if im.width > 2000:
        im = im.resize((2000, round(im.height * 2000 / im.width)), Image.LANCZOS)
    im.save(os.path.join(DST, out), fmt, **({'quality': 88} if fmt == 'JPEG' else {}))
    print(out, im.size)
