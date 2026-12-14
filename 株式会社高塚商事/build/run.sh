#!/bin/bash
# マスター再作成→再計算→値の書き戻し→概要書ビルド→描画
set -e
W=/tmp/claude-0/s/442015379088/scratchpad
cd $W
python3 tools/prep_master.py im/master_in.xlsx im/master_raw.xlsx gl > /dev/null
cd im && rm -rf recalc && mkdir recalc
timeout 300 soffice --headless --norestore -env:UserInstallation=file://$W/lo-calc --convert-to xlsx --outdir recalc master_raw.xlsx >/dev/null 2>&1
python3 /root/.claude/plugins/synced/88fd3bc4-f86f-4f70-8539-650c944222ea_4f59f5da-cf81-4443-8419-ba745686a7ff/ma-deal-docs/skills/ma-deal-docs/scripts/inject_cache.py master_raw.xlsx recalc/master_raw.xlsx master.xlsx
cd $W && python3 tools/build_im.py im/master.xlsx im/$1.pptx
cd im && rm -rf r_$1 && mkdir r_$1
timeout 300 soffice --headless --norestore -env:UserInstallation=file://$W/lo-qa --convert-to pdf --outdir r_$1 $1.pptx >/dev/null 2>&1
pdftoppm -jpeg -r 60 r_$1/$1.pdf r_$1/p
