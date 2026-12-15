"""高塚商事 ノンネームシート：依頼者から受領した現行フォーマット（build/nonname_format_261215.pptx、
事業内容5行＝業種・エリア・売上高・EBITDA・従業員）の値だけを差し替える。
方針：買手にポジティブに受け取られる書き方をする（マイナス表現は書かない）。数値は案件マスターから読み概数にする。
使い方: python build_nn.py master.xlsx 出力.pptx
"""
import sys, os
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.environ.get('MA_SKILL', '/home/user/github-1st/.claude/skills/ma-deal-docs/scripts'))
from nn_builder import *
from pptx.oxml.ns import qn
from openpyxl import load_workbook

MASTER, OUT = sys.argv[1:3]
wb = load_workbook(MASTER, data_only=True)
v = lambda sh, a: wb[sh][a].value
S36, S37 = v('PLハイライト', 'D4'), v('PLハイライト', 'E4')
AVG_TEN = v('従業員', 'J37')
N_EMP = sum(1 for r in range(5, 25) if v('従業員', f'C{r}'))
GROW = (S37 / S36 - 1) * 100
assert 2.5e8 <= S37 < 3.5e8 and 15 <= N_EMP <= 25 and GROW > 0 and AVG_TEN >= 10   # 下の文言の前提

prs = open_nn_template(os.path.join(HERE, 'nonname_format_261215.pptx'))
miss = fill_nonname(prs, {
    '業種': '物流業（輸出航空貨物の梱包・保税蔵置）',
    'エリア': '関東地方',
    '売上高': '3億円程度',
    '従業員': '20名程度',
    'ビジネス面': [
        '国際空港エリアで、輸出航空貨物の梱包から保税蔵置・検査まで一貫対応。',
        '大手国際物流会社・航空貨物代理店等との継続的な取引基盤を有する。',
        '税関長許可の保税蔵置場を自社で運営し、参入障壁の高い領域を確保。',
    ],
    '財務面': [
        f'直近期の売上高は前期比{GROW:.0f}％増と拡大基調。',
        '不動産を持たない身軽な事業構造で、税務上の繰越欠損金を有する。',
    ],
    '組織面': [
        f'平均勤続{AVG_TEN:.0f}年超のスタッフが在籍し、梱包・保税実務のノウハウを蓄積。',
        '現場責任者が業務全般を統括。代表者も円滑な引継ぎに協力予定。',
    ],
    '譲渡理由': '代表者の引退に伴う事業承継',
    'スキーム': '株式100％譲渡（代表は顧問として引継ぎ可能）',
    '希望株価': '応相談',
})
assert not miss, miss

# EBITDA行は記載しない（依頼者指示 2026/12：直近期の調整後EBITDAがマイナスのため）。
# 事業内容表を4行にし、空いた高さを特徴・強みの3行へ配分して補足事項以下の位置は動かさない
from pptx.util import Inches
tb = find_table(prs, '業種'); rows = tb.table._tbl.findall(qn('a:tr'))
ebitda = [tr for tr in rows if 'EBITDA' in ''.join(t.text or '' for t in tr.iter(qn('a:t')))][0]
dh = ebitda.get('h'); tb.table._tbl.remove(ebitda); tb.height = tb.height - int(dh)
move_text(prs, '特徴・強み', 4.24 - int(dh) / 914400)
ft = find_table(prs, 'ビジネス面')
place_table(ft, y=4.61 - int(dh) / 914400, heights=[r.height / 914400 + int(dh) / 914400 / 3 for r in ft.table.rows])

# 受領フォーマットの赤字（修正箇所の目印）は通常色（tx1）に戻す
for sh in prs.slides[0].shapes:
    if sh.has_table:
        for el in sh._element.iter(qn('a:srgbClr')):
            if el.get('val') == 'FF0000':
                el.tag = qn('a:schemeClr'); el.set('val', 'tx1')

BANNED = ['高塚', 'タカツカ', '庄司', '成田', '芝山', '山武', '千葉', '稲敷', '茨城', 'つくば', '筑波',
          'DHL', 'ディーエイチエル', '鴻池', 'Littelfuse', 'リテルヒューズ', '三徳', '航空集配', '国際空港上屋',
          '新千歳', '千歳', '北海道', '宮崎商会', '印東', 'ベルパック', 'グローバル人材', 'ホンダ',
          '東関', '395', '1990', '36年', 'エアポート物流', 'NACCS']
NEGATIVE = ['赤字', '損失', '債務超過', 'マイナス', '減少', '縮小', '低下', '悪化', '懸念', '課題']
assert not check_anonymity(prs, BANNED)
assert not check_anonymity(prs, NEGATIVE)
prs.save(OUT)
print('saved', OUT)
