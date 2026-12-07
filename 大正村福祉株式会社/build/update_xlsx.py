# -*- coding: utf-8 -*-
"""大正村福祉 評価・三期比較 v4 → v5：第22期（2026年6月期）決算を反映し、最新期込シートを2022〜2026年6月期の5期へ繰り上げ"""
import sys; sys.path.insert(0,'/tmp/claude-0/s/697334700434/scratchpad/work')
from sheetxml import Book, shift, shift2
from openpyxl.utils import get_column_letter as cl, column_index_from_string as ci
src,dst=sys.argv[1:3]
b=Book(src)
BS,PL,SG='BS(最新期込)','PL(最新期込)','SGA(最新期込)'

# ---------- 期ラベル ----------
for c,y in zip('CDEFG',range(2022,2027)): b.setv('Sheet1',f'{c}5',f'{y}年6月期')
b.setv('Sheet1','C2',2026)
for c,y in zip('DEF',(2021,2022,2023)): b.setv('BS',f'{c}5',f'{y}年6月期')   # 三期比較シートは2021〜2023のまま固定

# ---------- BS(最新期込)：D..H / J..N を1期繰上げ ----------
rows=range(6,81)
shift(b,BS,rows,[('D','E'),('E','F'),('F','G'),('G','H')])
shift(b,BS,rows,[('J','K'),('K','L'),('L','M'),('M','N')])
A26={7:187740344,8:46037799,9:0,10:259445,11:-276000,12:0,13:0,14:5500,
     31:77517855,32:5690331,33:4437175,34:2588756,35:673224,36:163912625,37:19500000,38:0,
     44:641281,45:47800,54:10000,55:2562000,56:127620,57:3390060,58:76480}
L26={7:0,8:23129230,9:2320800,10:1782200,11:1066356,12:0,13:14050,14:98000,
     30:44649000,31:1185000,32:62139692,47:7000000,54:371557967,55:371557967,56:371557967}
b.setv(BS,'C14','前払費用')
for col,data in (('H',A26),('N',L26)):
    for r in rows:
        raw=b.get(BS,f'{col}{r}')
        if r in data: b.setv(BS,f'{col}{r}',data[r])
        elif raw and raw[0]=='v': b.setv(BS,f'{col}{r}',None)
# 書式：繰上げで灰色書式のセルに数値が入った箇所を通常書式に
b.put(BS,'G58',b.get(BS,'G58'),style=b.cell(BS,'H58').get('s'))
b.put(BS,'C14',b.get(BS,'C14'),style=b.cell(BS,'C13').get('s'))
# PL特別損益（31〜37行）：千円表示の書式と売上高比の式を全期で統一
for r in range(31,38):
    for bc,rc in zip('CEGIK','DFHJL'):
        b.put(PL,f'{bc}{r}',b.get(PL,f'{bc}{r}'),style=b.cell(PL,f'{bc}33').get('s'))
        b.put(PL,f'{rc}{r}',('f',f'IF({bc}{r}=0,"",{bc}{r}/{bc}$10)'),style=b.cell(PL,f'{rc}33').get('s'))
# 2026年6月期の繰延資産合計（他期と同じ式に揃える）
b.setv(BS,'H71','=SUM(H72:H76)')

# ---------- PL / SGA：帳簿（2列）と修正（3列）ブロックを1期繰上げ ----------
book_pairs=[(cl(ci('C')+i),cl(ci('E')+i)) for i in range(8)]          # C..J <- E..L
mod_pairs=[(cl(ci('R')+i),cl(ci('U')+i)) for i in range(12)]          # R..AC <- U..AF
dlt=lambda c: -3 if c>=ci('Q') else (-2 if ci('C')<=c<=ci('L') else 0)
SAME={PL,SG}
for sh,rr in ((PL,range(5,43)),(SG,range(5,48))):
    shift2(b,sh,rr,book_pairs,dlt,SAME); shift2(b,sh,rr,mod_pairs,dlt,SAME)
# 見出しは 'BS(最新期込)'!D5.. / Sheet1 を参照（繰上げ後も期ラベルは自動で追随）

# --- PL 2026年6月期（帳簿 K列） ---
PL26={10:263409983,11:10203967,20:347360,21:400,22:6234977,25:506171,31:4000,32:0,33:0,35:3,36:0,37:0,39:11507376}
for r in range(5,43):
    raw=b.get(PL,f'K{r}')
    if r in PL26: b.setv(PL,f'K{r}',PL26[r])
    elif raw and raw[0]=='v': b.setv(PL,f'K{r}',None)
    # 売上高比（L列）を他期と同じ式に
    if r in PL26 or r in (15,16,17,18,19,24,29,30,34,38,40):
        b.setv(PL,f'L{r}',f'=IF(K{r}=0,"",K{r}/K$10)')
for r in (41,42): b.setv(PL,f'K{r}',None)
# --- PL 2026年6月期（修正 AD/AE/AF） ---
for r in range(5,43):
    raw=b.get(PL,f'AE{r}')
    if raw and raw[0]=='v': b.setv(PL,f'AE{r}',None)
for r in (11,20,21,22,25,31,32,33,35,36,37):
    b.setv(PL,f'AD{r}',f'=K{r}'); b.setv(PL,f'AF{r}',f'=IF(ISERROR(AD{r}+AE{r}),"",AD{r}+AE{r})')
b.setv(PL,'AE22',-6099276)      # 26/6期 雑収入のうち非経常分（補助金・保険金）を控除、昼食代・ペナルティ135,701円を残す
b.setv(PL,'AE25','=-AD25'); b.setv(PL,'AE31','=-AD31'); b.setv(PL,'AE35','=-AD35')
b.setv(PL,'AD30','=SUM(AD31:AD33)'); b.setv(PL,'AE30','=SUM(AE31:AE33)'); b.setv(PL,'AF30','=AD30+AE30')
b.setv(PL,'AD34','=SUM(AD35:AD37)'); b.setv(PL,'AE34','=SUM(AE35:AE37)'); b.setv(PL,'AF34','=AD34+AE34')
b.setv(PL,'AE19','=SUM(AE20:AE23)'); b.setv(PL,'AE24','=SUM(AE25:AE28)')
# 25/6期（繰上げ後 AA/AB/AC）：支払利息・固定資産売却益が控除漏れだったため他期と同じ扱いに揃える
b.setv(PL,'AB25','=-AA25'); b.setv(PL,'AB33','=-AA33')
b.setv(PL,'AB30','=SUM(AB31:AB33)'); b.setv(PL,'AA30','=SUM(AA31:AA33)')
b.setv(PL,'AH22','経常的に発生している収入を残し、それ以外の修正を行う。26/6期は補助金（物価高騰支援金1,516千円・人材確保職場環境改善等補助金1,588千円・処遇改善緊急補助金2,370千円）と保険金（625千円）を一過性として控除し、昼食代・ペナルティ136千円を残す。')
b.setv(PL,'AH23','残した項目：燃油支援金、昼食代（従業員）、保険金（アフラック・JA共済）（〜25/6期）')
# 加重平均（直近50%・前期30%・前々期20%）：2024・2025・2026年6月期
for c in ('W55','W56','U56','AC59'): b.setv(PL,c,None)
b.setv(PL,'X56','加重平均割合：')
b.setv(PL,'Z55','▼'); b.setv(PL,'AC55','▼'); b.setv(PL,'AF55','▼')
b.setv(PL,'Z56',0.2); b.setv(PL,'AC56',0.3); b.setv(PL,'AF56',0.5)
b.setv(PL,'AB58','「修正後」税引前当期純利益の三期加重平均（2024〜2026年6月期）＝')
b.setv(PL,'AC58','=Z39*Z56+AC39*AC56+AF39*AF56')
for c in ('AI39','AI40','AJ40','AI55','AJ55'): b.setv(PL,c,None)   # 旧・進行期（7か月）年換算メモを削除

# --- SGA 2026年6月期 ---
SG26={6:26800000,8:127847725,9:5715831,10:338978,13:422900,14:1165689,15:129068,16:5008531,17:11292541,
      18:8403641,19:3863362,20:1835013,21:4001822,22:6970431,23:2690130,24:0,25:160452,26:661870,27:59700,
      28:47188,29:1265266,30:1800505,31:2673667,32:0,33:0,34:0,35:0,36:0}
for r in range(6,47):
    raw=b.get(SG,f'K{r}')
    if r in SG26: b.setv(SG,f'K{r}',SG26[r])
    elif raw and raw[0]=='v': b.setv(SG,f'K{r}',None)
# 売上高比：全期 X/X$5 に統一（旧版は一部 $E$5 固定参照の誤り）
for r in list(range(6,11))+list(range(12,48)):
    if b.get(SG,f'B{r}') is None: continue
    for bc,rc in zip('CEGIK','DFHJL'):
        b.setv(SG,f'{rc}{r}',f'=IF({bc}{r}=0,"",{bc}{r}/{bc}$5)')
for c in 'DFHJL': b.setv(SG,f'{c}5',"='PL(最新期込)'!%s10"%c)
for r in range(5,48):
    raw=b.get(SG,f'AE{r}')
    if raw and raw[0]=='v': b.setv(SG,f'AE{r}',None)
for r in range(13,47):
    if b.get(SG,f'B{r}') is None: continue
    b.setv(SG,f'AD{r}',f'=K{r}'); b.setv(SG,f'AF{r}',f'=IF(ISERROR(AD{r}+AE{r}),"",AD{r}+AE{r})')
b.setv(SG,'AE6','=-AD6'); b.setv(SG,'AE7',12000000); b.setv(SG,'AE9','=(AE6+AE7)*15%')
b.setv(SG,'AE19',-1300000); b.setv(SG,'AE26','=-AD26'); b.setv(SG,'AE32','=-AD32'); b.setv(SG,'AE33','=-AD33')
b.setv(SG,'AH26','不動産購入の際の仲介手数料分。事業用不動産ではないため、控除。26/6期（661,870円）も前期までと同様に一過性として控除（内容は要確認）。')
b.setv(SG,'AH6','退任予定の役員の報酬を全額控除し、新任役員報酬12,000千円を計上。26/6期は齋藤英臣19,600千円・齋藤美香3,600千円・齋藤淳寿3,000千円・池田広史600千円（役員給与等の内訳書）。')

# ---------- 評価シートを2026年6月期基準に付け替え ----------
E='営業権(EBITDA) '
b.setv(E,'D7',"='PL(最新期込)'!AF18")       # 2026年6月期 修正後営業利益
b.setv(E,'D8',"='SGA(最新期込)'!AD17")      # 2026年6月期 減価償却費
b.setv(E,'H13',"='BS(最新期込)'!X77")       # 時価純資産（2026/6）
J='営業権(JMA)'
b.setv(J,'C11','10年国債利回り(2026/6/30現在・要確認)')
Y='営業権(年買法)'
b.setv(Y,'D6',"='PL(最新期込)'!AC58")
b.setv(Y,'H10',"='BS(最新期込)'!X77")
H='希望株価計算用｜営業権(JMA)'
b.setv(H,'H9',"='BS(最新期込)'!X77"); b.setv(H,'D10',"='BS(最新期込)'!X78"); b.setv(H,'D32',"='BS(最新期込)'!X77")
b.save(dst); print('saved',dst)
# 10年国債利回り：基準日2026/6/30の引け後集計 2.657%（確定値は要確認）
b2=Book(dst)
for sh in ('営業権(JMA)','希望株価計算用｜営業権(JMA)'):
    b2.setv(sh,'D11',0.02657); b2.setv(sh,'C11','10年国債利回り(2026/6/30・要確認)')
b2.save(dst); print('rate set')
