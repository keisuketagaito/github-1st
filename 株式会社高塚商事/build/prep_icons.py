"""概要書のLP型頁で使うアイコン（線画）をPNGにする。写真が届くまでは事業カード・工程図をアイコンで見せる。

出典：Lucide（lucide-static、ISCライセンス）。`npm pack lucide-static@0.460.0` で取得した SVG を cairosvg で変換。
使い方: python prep_icons.py <lucide-static/package/icons> <出力フォルダ>
  - card_*.png : 事業カード上部の淡色パネル（ICE地・紺の線画）。fit_pic(bg=ICE) で切らずに置く
  - nv_*.png   : 透過背景・紺の線画（白丸の上や白地に置く）
  - wh_*.png   : 透過背景・白の線画（紺地の上に置く）
"""
import os, sys, io
import cairosvg
from PIL import Image

SRC, DST = sys.argv[1:3]
os.makedirs(DST, exist_ok=True)
NAVY, WHITE, ICE = '#0B3041', '#FFFFFF', (0xEE, 0xF5, 0xFB)
ICONS = {  # 出力名: lucide のアイコン名
    'pack': 'package', 'bond': 'warehouse', 'scan': 'scan-search', 'plane': 'plane-takeoff', 'truck': 'truck',
    'factory': 'factory', 'office': 'clipboard-list', 'shield': 'shield-check', 'snow': 'snowflake',
    'cut': 'scissors', 'fork': 'forklift', 'cctv': 'cctv', 'chassis': 'container', 'hammer': 'hammer',
    'users': 'users', 'building': 'building-2', 'stamp': 'stamp', 'boxes': 'boxes', 'pin': 'map-pin',
}


def svg_png(name, color, px, sw):
    svg = open(os.path.join(SRC, f'{name}.svg'), encoding='utf-8').read()
    svg = svg.replace('currentColor', color).replace('stroke-width="2"', f'stroke-width="{sw}"')
    return Image.open(io.BytesIO(cairosvg.svg2png(bytestring=svg.encode(), output_width=px, output_height=px)))


for out, name in ICONS.items():
    svg_png(name, NAVY, 512, 1.6).save(os.path.join(DST, f'nv_{out}.png'))
    svg_png(name, WHITE, 512, 1.6).save(os.path.join(DST, f'wh_{out}.png'))
    # 事業カード用パネル（2.63:1.78 の比率、アイコンは高さの44%）
    W, H = 1052, 712
    bg = Image.new('RGBA', (W, H), ICE + (255,))
    from PIL import ImageDraw
    r = int(H * 0.33)
    ImageDraw.Draw(bg).ellipse((W // 2 - r, H // 2 - r, W // 2 + r, H // 2 + r), fill=(0xD3, 0xE7, 0xF6, 255))
    ic = svg_png(name, NAVY, int(H * 0.40), 1.5)
    bg.alpha_composite(ic, ((W - ic.width) // 2, (H - ic.height) // 2))
    bg.convert('RGB').save(os.path.join(DST, f'card_{out}.png'))
print(len(ICONS), 'icons ->', DST)
