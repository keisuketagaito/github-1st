set -e
S=/tmp/claude-0/s/697334700434/scratchpad; cd $S
python3 work/update_xlsx.py in/val_v4.xlsx work/v5_raw.xlsx
mkdir -p recalc4; work/lorecalc.sh work/v5_raw.xlsx recalc4 >/dev/null
python3 work/inject.py work/v5_raw.xlsx recalc4/v5_raw.xlsx work/v5.xlsx "Sheet1|BS|PL|SGA|BS(最新期込)|PL(最新期込)|SGA(最新期込)|営業権(JMA)|営業権(EBITDA) |営業権(年買法)|希望株価計算用｜営業権(JMA)"
mkdir -p rend; python3 work/render_ranges.py work/v5.xlsx rend/r.xlsx
cd rend; timeout 200 soffice --headless --norestore -env:UserInstallation=file:///tmp/lo-calc --convert-to pdf r.xlsx >/dev/null 2>&1
pdftoppm -r 220 -png r.pdf p
python3 - <<'P'
from PIL import Image, ImageChops
for i in (1,2,3):
    im=Image.open(f'p-{i}.png').convert('RGB'); bg=Image.new('RGB',im.size,(255,255,255))
    bb=ImageChops.difference(im,bg).getbbox(); im.crop((bb[0]-6,bb[1]-6,bb[2]+6,bb[3]+6)).save(f'c{i}.png')
P
