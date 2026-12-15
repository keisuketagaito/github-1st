"""高塚商事 ノンネームシート：当社テンプレート（nonname_template.pptx）の値だけを差し替える。
数値は案件マスターから読み、レンジ・概数に丸める。使い方: python build_nn.py master.xlsx 出力.pptx
"""
import sys, os
sys.path.insert(0, os.environ.get('MA_SKILL', '/home/user/github-1st/.claude/skills/ma-deal-docs/scripts'))
from nn_builder import *
from openpyxl import load_workbook

MASTER, OUT = sys.argv[1:3]
wb = load_workbook(MASTER, data_only=True)
v = lambda sh, a: wb[sh][a].value
S36, S37 = v('PLハイライト', 'D4'), v('PLハイライト', 'E4')
TOP5 = sum(v('取引先', f'K{r}') for r in range(5, 10)) / v('取引先', 'K16')
AVG_TEN = v('従業員', 'J37')
N_EMP = sum(1 for r in range(5, 25) if v('従業員', f'C{r}'))
assert S37 < 5e8 and 10 <= N_EMP < 30                                   # レンジの前提

prs = open_nn_template()
miss = fill_nonname(prs, {
    '業種': '物流業（輸出航空貨物の梱包・保税蔵置）',
    'エリア': '関東',
    '売上高': '5億円未満',
    '従業員': '10～30名',
    'ビジネス面': [
        '国際空港エリアの自社倉庫（税関長許可の保税蔵置場）で、輸出航空貨物の梱包から保税蔵置・検査まで一貫受託',
        f'大手国際物流会社・航空貨物代理店・大手物流会社と継続取引（上位5社で売上の約{TOP5 * 100:.0f}％）',
        '顧客工場構内での梱包請負、事務作業受託へと業務を拡大',
        '許可・設備・人材が揃った状態で、航空貨物の出荷前工程を取り込める（弊社の評価）',
    ],
    '財務面': [
        f'直近期の売上高は前期比{(S37 / S36 - 1) * 100:.0f}％増。固定的な原価が重く、直近3期は営業赤字（調整後EBITDAもマイナス）',
        '不動産は保有せず賃借。借入あり・債務超過。税務上の繰越欠損金あり',
    ],
    '組織面': [
        '現場責任者が業務全般を統括。自社倉庫と顧客工場構内の2拠点体制',
        f'従業員の平均勤続年数は約{AVG_TEN:.0f}年で、梱包・保税実務の経験者が中心',
        '代表者は引退予定。引継ぎ期間は顧問として協力可能',
    ],
    '譲渡理由': '代表者の引退に伴う事業承継',
    'スキーム': '株式100％譲渡',
    '希望譲渡価額': '応相談',
})
assert not miss, miss
place_table(find_table(prs, '業種'), y=1.36, heights=[0.40] * 4)
move_text(prs, '特徴・強み', 3.36)
place_table(find_table(prs, 'ビジネス面'), y=3.74, heights=[1.66, 0.84, 0.84])
move_text(prs, '補足事項', 7.22)
place_table(find_table(prs, '譲渡理由'), y=7.59)

BANNED = ['高塚', 'タカツカ', '庄司', '成田', '芝山', '山武', '千葉', '稲敷', '茨城', 'つくば', '筑波',
          'DHL', 'ディーエイチエル', '鴻池', 'Littelfuse', 'リテルヒューズ', '三徳', '航空集配', '国際空港上屋',
          '新千歳', '千歳', '北海道', '宮崎商会', '印東', 'ベルパック', 'グローバル人材', 'ホンダ',
          '東関', '395', '1990', '36年', 'エアポート物流', 'NACCS']
ng = check_anonymity(prs, BANNED)
assert not ng, ng
prs.save(OUT)
print('saved', OUT)
