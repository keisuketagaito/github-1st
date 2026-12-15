#!/bin/bash
# 案件マスターの再生成：build_master.py → LibreOffice 再計算 → vr_prep（評価書用の非表示設定）→ inject_cache
# 使い方：MA_WORK=<作業フォルダ> bash recalc.sh   （出力：$MA_WORK/master/master.xlsx）
set -e
S=${MA_WORK:?MA_WORK を指定}
D=$(cd "$(dirname "$0")" && pwd)
K=/home/user/github-1st/.claude/skills/ma-deal-docs/scripts
python3 "$D/build_master.py"
cd "$S/master" && rm -rf recalc && timeout 300 soffice --headless --norestore -env:UserInstallation=file:///tmp/lo-calc --convert-to xlsx --outdir recalc master_raw.xlsx >/dev/null 2>&1
# 修正PL・修正SGAは第2期・第3期（I〜N列）のみ評価書に貼る（第1期 F〜H列・進行期 O〜Q列は非表示）
python3 - <<PY
import sys; sys.path.insert(0, '$K')
import vr_prep
SPEC = [s for s in vr_prep.SPEC if not s[0].startswith('修正PL') and not s[0].startswith('修正SGA')] + [
    ('修正PL', 5, 56, 'IJKLMN', (3, 4), 'CDEFGHOPQ', 'B3:N56', '修正PLの算定［正常収益力の集計］'),
    ('修正SGA', 5, 39, 'IJKLMN', (3, 4), 'CDEFGHOPQ', 'B3:N39', '販管費及び一般管理費の修正')]
vr_prep.prep('master_raw.xlsx', 'recalc/master_raw.xlsx', 'master_raw2.xlsx', SPEC)
PY
python3 $K/inject_cache.py master_raw2.xlsx recalc/master_raw.xlsx master.xlsx
echo "done: $S/master/master.xlsx"
