"""高塚商事 案件マスター：概要書（公式テンプレート版）に向けた修正。

- 株主：2025年11月4日の贈与により庄司和夫氏が100%（26/5期 別表二・株式贈与契約書）
- 取引先・仕入先・外注先：35期（総勘定元帳）を追加し、35/36/37期の3期構成に組み替え
- 従業員：氏名・生年月日・入社日は貼付対象外（非表示）、年齢・勤続はDATEDIF
- 財務入力（BS/PL/CR/SGA）：使わない期の列・空の科目行を非表示（財務情報詳細にそのまま貼る）
- IM追加シート：売上構成・沿革・許認可・その他補足（貼付範囲）
使い方: python prep_master.py 入力.xlsx 出力.xlsx 元帳フォルダ
"""
import sys, os, copy
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, '/root/.claude/plugins/synced/88fd3bc4-f86f-4f70-8539-650c944222ea_4f59f5da-cf81-4443-8419-ba745686a7ff/ma-deal-docs/skills/ma-deal-docs/scripts')
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from master_im_style import *
from glparse import agg

SRC, OUT, GL = sys.argv[1:4]
wb = load_workbook(SRC)
vals = load_workbook(SRC, data_only=True)
REG = []


def label(ws, rng, page):
    paste(ws, rng, page, REG, cell='A1')


# ---------------------------------------------------------------- 25/5期：決算書（Excel、2026年12月受領）で確定
# 元帳からの再構成値は決算書と全科目一致。差額として置いていた410円・371円を決算書どおりに振り替える
ws = wb['BS(借方)']
ws['D12'] = 958200                    # 未収消費税等（決算書）
ws['D14'] = 0                         # 元帳未掲載差額 → 解消
ws['B65'] = '※第35期～第37期は決算報告書（第36期は2026年12月受領のExcel版）による。'
ws = wb['PL']
ws['E23'] = 811826                    # 雑収入：鉄屑売却 他（決算書 雑益内訳）
ws['B25'] = '雑収入（消費税差額）'
ws['E25'] = 410
ws['B59'] = '※24/5期・25/5期の雑収入には㈱ホンダロジスティクスからの立退解決金各10,000千円（非経常）を含む。'
ws = wb['その他']
for r in range(4, 40):
    if ws.cell(r, 4).value and '読取不可' in str(ws.cell(r, 4).value):
        ws.cell(r, 4, '36期（2025年5月期）決算書をExcelで受領し確認済み（元帳からの集計と全科目一致。未収消費税等・雑収入の410円を振替）。'
                      '※他社仲介作成の資料はなし（2026年10月30日確認）')
        ws.cell(r, 5, '－（解消）')

# ---------------------------------------------------------------- 株主・取締役・会社概要
ws = wb['株主']
for c in 'BCDEFGH':
    ws[f'{c}6'] = None
ws['B5'] = 1; ws['C5'] = '庄司　和夫'; ws['D5'] = '代表取締役'; ws['E5'] = '=取締役!F5'; ws['F5'] = 1000
ws['H5'] = '2025年11月4日、前株主2名（600株・400株）から贈与により取得'
ws['B17'] = '※2026年5月期 法人税申告書（別表二）・株式贈与契約書（2025年11月4日）による。2025年5月期末の株主は前株主2名（別表二）。株主名簿・譲渡承認の手続は要確認。'
for r in [4] + list(range(6, 15)):
    ws.row_dimensions[r].hidden = True
label(ws, 'B2:H15', '株主及び役員（株主）')

ws = wb['取締役']
ws['H5'] = '2019年3月就任。発行済株式の100%を保有。金融機関借入の連帯保証人'
ws.row_dimensions[4].hidden = True
for r in range(6, 15):
    ws.row_dimensions[r].hidden = True
label(ws, 'B2:H15', '株主及び役員（役員）')

ws = wb['会社概要']
ws['C9'] = '庄司　和夫（1,000株／100.0%）　※2025年11月に前株主2名から贈与により取得'
ws['C15'] = '代表者の引退に伴う事業承継（前株主は2025年11月に保有株式を代表者へ贈与し、事業から離脱済み）'
label(ws, 'B2:C15', '基本情報（会社概要）')

# ---------------------------------------------------------------- 取引先・仕入先・外注先（35/36/37期）
def g35(paths, accs, side):
    return agg([f'{GL}/{p}' for p in paths], set(accs), side=side)


SALES35 = g35(['NRT35.csv', 'TKB35.csv'], ['4101', '4102', '4103', '4104'], 'cr')
MAT35 = g35(['NRT35.csv', 'TKB35.csv'], ['4325'], 'dr')       # 35期は梱包資材を消耗品費で計上
OUT35 = g35(['NRT35.csv', 'TKB35.csv'], ['4321'], 'dr')
PERIODS = ['24年5月期\n（第35期）', '25年5月期\n（第36期）', '26年5月期\n（第37期）']


def rebuild(name, c_amt, rows_used, amt35, totals, sub, extra_rows=(), hide=()):
    """c_amt: 先頭の金額列。既存の36期・37期の値を2列右へ移し、先頭に35期を入れる。totals: 期ごとの決算書合計（数式）"""
    ws = wb[name]; v = vals[name]
    cA = c_amt; cols = [cA, cA + 2, cA + 4]
    for r, nm in extra_rows:            # 35期のみの相手先を空き行に追加
        ws.cell(r, 3, nm[0]); ws.cell(r, 4, nm[1]); ws.cell(r, 5, nm[2])
        for j, cc in enumerate(range(2, cA)):
            pass
    for r in range(5, 15):
        nm = ws.cell(r, 3).value
        old36, old37 = v.cell(r, cA).value, v.cell(r, cA + 2).value
        if not nm:
            for c in cols:
                ws.cell(r, c, None); ws.cell(r, c + 1, None)
            ws.row_dimensions[r].hidden = True
            continue
        ws.cell(r, cols[0], round(amt35.get(nm, 0)))
        ws.cell(r, cols[1], old36 if isinstance(old36, (int, float)) else 0)
        ws.cell(r, cols[2], old37 if isinstance(old37, (int, float)) else 0)
        for c in cols:
            ws.cell(r, c + 1, f'={ws.cell(r, c).coordinate}/{ws.cell(16, c).column_letter}$16')
            ws.cell(r, c).number_format = KI; ws.cell(r, c + 1).number_format = PI
    for c, tot in zip(cols, totals):
        L = ws.cell(16, c).column_letter
        ws.cell(15, c, f'={tot}-SUM({L}5:{L}14)'); ws.cell(15, c + 1, f'={L}15/{L}$16')
        ws.cell(16, c, f'={tot}'); ws.cell(16, c + 1, '-')
        ws.cell(15, c).number_format = KI; ws.cell(15, c + 1).number_format = PI; ws.cell(16, c).number_format = KI
    for j, p in enumerate(PERIODS):
        ws.cell(3, cols[j], p)
        ws.cell(4, cols[j], sub); ws.cell(4, cols[j] + 1, '構成比')
    hide_cols(ws, *hide)
    return ws


# 取引先：B№ C得意先 D取引内容 E所在地 F業種等(非表示) G-L 3期 M備考(非表示)
ws = rebuild('取引先', 7, None, SALES35, ['PL!C11', 'PL!E11', 'PL!G11'], '売上高', hide=('F', 'M'))
ws['B18'] = ('※総勘定元帳（成田・つくば）の売上計上額を取引先別に集計（税抜）。構成比は決算書の売上高に対する比率。'
             '24年5月期のその他には国際エキスプレス5,367千円、㈱コイケ2,715千円等を含む。')
ws['C15'] = 'その他'
label(ws, 'B2:M16', '主要得意先の推移')

# 仕入先：B№ C仕入先 D内容 E所在地 F-K 3期 L備考(非表示)
ws = rebuild('仕入先', 6, None, MAT35, ['CR!C36', 'CR!E14', 'CR!G14'], '仕入高', hide=('L',))
ws['B18'] = ('※総勘定元帳の原材料仕入高（24年5月期は梱包資材を消耗品費で計上していたため消耗品費）を仕入先別に集計（税抜）。'
             '24年5月期のその他には㈲ベルパック8,969千円（梱包資材・作業）を含む。')
label(ws, 'B2:K16', '主要仕入先の推移')

# 外注先：B№ C外注先 D内容 E所在地 F業種等(非表示) G-L 3期
ws = wb['外注先']
ws['C13'] = '㈱ベストサービス'; ws['D13'] = '梱包作業'; ws['E13'] = '要確認'
ws['C14'] = '㈱ホンダロジスティクス'; ws['D14'] = '保税取扱料（旧拠点）'; ws['E14'] = '栃木県芳賀郡'
for r in (13, 14):
    row_style(ws, 12, r, 2, 12)
    ws.cell(r, 2, r - 4)
ws = rebuild('外注先', 7, None, OUT35, ['CR!C33', 'CR!E33', 'CR!G33'], '外注費', hide=('F',))
ws['B18'] = '※総勘定元帳の外注費を外注先別に集計（税抜）。構成比は決算書（製造原価報告書）の外注費に対する比率。'
label(ws, 'B2:L16', '主要外注先の推移')

# ---------------------------------------------------------------- 従業員
ws = wb['従業員']
for r in range(5, 25):
    ws[f'H{r}'] = f'=DATEDIF(G{r},$G$2,"Y")'
    ws[f'J{r}'] = f'=DATEDIF(I{r},$G$2,"Y")'
hide_cols(ws, 'C', 'G', 'I', 'N', 'O', 'P')
for r in range(25, 36):
    ws.row_dimensions[r].hidden = True
label(ws, 'B4:Q24', '従業員一覧')

# ---------------------------------------------------------------- 財務入力：未使用の期・空の科目行を非表示
def tidy(name, period_cols, unused_cols, r0, r1, keep_rows=()):
    ws = wb[name]; v = vals[name]
    hide_cols(ws, *unused_cols)
    for r in range(r0, r1 + 1):
        lab = v.cell(r, 2).value
        nums = [v.cell(r, c).value for c in period_cols]
        empty = all((x in (None, '', 0, '0', '-')) for x in nums)
        if r in keep_rows:
            continue
        if lab is None and empty:
            ws.row_dimensions[r].hidden = True
        elif empty and not str(lab).startswith(('【', '資産', '負債', '純資産')):
            ws.row_dimensions[r].hidden = True


tidy('BS(借方)', [3, 4, 5, 7], ['F'], 5, 78)
tidy('BS (貸方)', [3, 4, 5, 7], ['F'], 5, 68)
tidy('PL', [3, 5, 7, 11], ['I', 'J'], 5, 77)
tidy('CR', [3, 5, 7, 11], ['I', 'J'], 7, 62)
tidy('SGA', [3, 5, 7, 11], ['I', 'J'], 5, 54)
for nm, rs in (('BS(借方)', (56, 63)), ('BS (貸方)', (39, 49, 53)), ('PL', (57,)), ('CR', (7, 24, 49))):
    for r in rs:
        wb[nm].row_dimensions[r].hidden = True

# ---------------------------------------------------------------- 売上構成（区分別）
ws = im_sheet(wb, '売上構成', '売上区分別の推移（IM：事業内容と売上区分）')
cw(ws, {'B': 2.3, 'C': 3.45, 'D': 0.95, 'E': 0.62, 'F': 0.95, 'G': 0.62, 'H': 0.95, 'I': 0.62})
put(ws, 3, 9, '(単位：千円)', 'unit', border=None)
row(ws, 4, 2, ['区分', '主な内容・顧客', PERIODS[0], '構成比', PERIODS[1], '構成比', PERIODS[2], '構成比'], 'hdr', height=28)
SEG = [('梱包収入', '輸出航空貨物の梱包（成田）、顧客工場・倉庫内での構内梱包請負（つくば等）', 5),
       ('梱包外収入（保税・輸出入作業）', '保税蔵置場での保税取扱・爆発物検査・ラベリング、輸出入作業', 6),
       ('その他収入（業務請負等）', 'DHL向け業務請負（新千歳の事務作業受託等）、空港上屋での作業請負', 7),
       ('賃貸収入', '旧拠点での転貸収入（拠点移転に伴い36期で終了）', 8)]
for i, (lab, desc, pr) in enumerate(SEG):
    r = 5 + i
    row(ws, r, 2, [lab, desc] + sum([[f'=PL!{c}{pr}', f'=IFERROR(PL!{c}{pr}/PL!{c}11,"")'] for c in 'CEG'], []),
        ['lab', 'txt'] + ['num', 'num'] * 3, fmts=[None, None] + [KI, PI] * 3, height=30)
    for c in (5, 7, 9):
        ws.cell(r, c).font = Font(name=NUM, size=9)
row(ws, 9, 2, ['合計', ''] + sum([[f'=PL!{c}11', 1] for c in 'CEG'], []), ['sub', 'sub'] + ['subn', 'subn'] * 3,
    fmts=[None, None] + [KI, PI] * 3, height=19)
label(ws, 'B3:I9', '売上区分別の推移')

# ---------------------------------------------------------------- 沿革
ws = im_sheet(wb, '沿革', '沿革（IM：Appendix）')
cw(ws, {'B': 1.3, 'C': 9.4})
row(ws, 3, 2, ['年月', '出来事'], 'hdr', height=19)
HIST = [('1990年5月', '有限会社高塚商事として設立'), ('2004年7月', '株式会社へ組織変更'),
        ('2005年3月', '旧拠点（千葉県山武郡芝山町菱田）に掘り井戸・舗装等を整備'), ('2011年12月', '旧拠点にテント倉庫を設置'),
        ('2013年6月', '段ボール裁断機（レシプロカッティングツール）を導入'),
        ('2013年7月', '事業目的に倉庫業・労働者派遣事業・貨物利用運送事業等を追加'),
        ('2019年3月', '庄司和夫が代表取締役に就任'),
        ('2022年9月', 'DHLグローバルフォワーディングジャパン㈱と物品・役務取引基本契約を締結'),
        ('2024年8月', '本店を成田エアポート物流ビジネスセンター（芝山町岩山）へ移転'),
        ('2024年12月', '東京税関長より保税蔵置場の許可を取得（成田 保税蔵置場）'),
        ('2025年1月', '日本政策金融公庫より20,000千円を借入'),
        ('2025年6月', 'DHL新千歳拠点での輸出入オペレーション事務の受託を開始'),
        ('2025年11月', '前株主2名が保有株式の全部（1,000株）を庄司和夫へ贈与'),
        ('2026年5月', '倉庫・事務所の定期建物転貸借契約（2029年4月まで）を締結')]
for i, (ym, ev) in enumerate(HIST):
    row(ws, 4 + i, 2, [ym, ev], ['lab', 'txt'], height=21)
label(ws, f'B3:C{3 + len(HIST)}', '沿革')

# ---------------------------------------------------------------- 許認可
ws = im_sheet(wb, '許認可', '許認可等（IM：保有設備・許認可）')
cw(ws, {'B': 1.75, 'C': 2.3, 'D': 2.0, 'E': 4.95})
row(ws, 3, 2, ['許認可等', '番号・所管', '有効期間等', '備考'], 'hdr', height=19)
LIC = [('保税蔵置場許可', '東京税関長 東関第395号', '2024/12/24～2030/11/30', '蔵置貨物：輸出一般貨物・輸出冷凍冷蔵貨物（営業用）'),
       ('労働者派遣事業', '要確認', '要確認', '定款の事業目的に記載。許可の有無は要確認'),
       ('貨物利用運送事業', '要確認', '要確認', '定款の事業目的に記載。登録の有無は要確認')]
for i, x in enumerate(LIC):
    row(ws, 4 + i, 2, list(x), ['lab', 'txt', 'txt', 'txt'], height=21)
label(ws, 'B3:E6', '保有設備・許認可（許認可）')

# ---------------------------------------------------------------- その他補足
ws = im_sheet(wb, 'その他補足', 'その他補足情報（IM：Appendix）')
cw(ws, {'B': 2.0, 'C': 8.7})
row(ws, 3, 2, ['項目', '内容'], 'hdr', height=19)
SUP = [('取引金融機関', '佐原信用金庫（成田支店・潮来支店）、日本政策金融公庫（千葉支店）、常陽銀行（潮来支店）'),
       ('借入金', '="長期借入金"&TEXT(\'BS (貸方)\'!E19/1000,"#,##0")&"千円（2026年5月期末：佐原信用金庫・日本政策金融公庫）。2026年9月に佐原信用金庫より短期借入3,000千円。いずれも代表者が連帯保証"'),
       ('税務上の繰越欠損金', '翌期へ繰り越す欠損金額 99,097千円（2026年5月期 法人税申告書 別表七(一)）'),
       ('顧問税理士', '税理士法人岩本会計（茨城県潮来市）'),
       ('決算期', '5月末日（申告：東金税務署）'),
       ('主要契約', 'DHL物品・役務取引基本契約（2022年9月、自動更新）、同個別契約（新千歳・2025年6月～）、定期建物転貸借契約（航空集配サービス㈱、2026年5月～2029年4月）'),
       ('リース・レンタル', 'フォークリフト（トヨタL&F）、ユニットハウス（レンタックス）をレンタルで調達（契約条件・残期間は要確認）'),
       ('退職金制度', '="中小企業退職金共済に加入（2026年5月期 掛金"&TEXT(CR!G41/1000,"#,##0")&"千円）。中退共以外の給付の有無は要確認"'),
       ('就業規則・労務', '就業規則・36協定の整備状況は要確認')]
for i, (a, b) in enumerate(SUP):
    row(ws, 4 + i, 2, [a, b], ['lab', 'txt'], height=24)
label(ws, f'B3:C{3 + len(SUP)}', 'その他補足情報')

# ---------------------------------------------------------------- その他（要確認事項）：株主の論点を更新
ws = wb['その他']
for r in range(4, 40):
    if ws.cell(r, 4).value and '株主名簿・定款の受領' in str(ws.cell(r, 4).value):
        ws.cell(r, 4, '株主は2025年11月4日の贈与により庄司和夫氏100%（26/5期 別表二・贈与契約書）。株券発行会社のため株券の交付の有無、'
                      '譲渡承認の手続（議事録）、株主名簿の書換え、贈与税申告を確認')
        ws.cell(r, 5, '株主名簿・定款・承認議事録・株券・贈与税申告書')

# ---------------------------------------------------------------- 貼付範囲一覧
ws = wb['設備']
hide_cols(ws, 'E', 'H')
for r in list(range(9, 13)) + list(range(14, 24)):
    ws.row_dimensions[r].hidden = True
for nm, ref in (('PLハイライト', 'B2:F37'), ('BSハイライト', 'B2:F21'), ('拠点(本社等)', 'B2:G3'),
                ('不動産(賃借) ', 'B3:J6'), ('設備', 'B2:K13'), ('月次推移', 'B3:D18')):
    paste(wb[nm], ref, nm.strip(), REG, cell='A1')
# ---------------------------------------------------------------- 描画チェックを踏まえた体裁の調整（概要書の表を折り返させない）
ws = wb['会社概要']
ws['C5'] = '成田事業所（本社同所：5F倉庫1,567㎡は保税蔵置場、2F事務所）、つくば事業所（顧客工場構内）、顧客倉庫内での構内梱包、DHL新千歳での事務作業受託'
ws['C6'] = '1990年5月24日（2004年7月に株式会社へ組織変更）'
ws['C7'] = '10,000千円（発行済株式1,000株、株券発行会社）'
ws['C9'] = '庄司　和夫（1,000株／100.0%）'
ws['C10'] = '輸出航空貨物の梱包、保税蔵置場の運営（保税取扱・爆発物検査）、顧客構内での梱包請負、フォワーダー向け事務作業受託、梱包資材の販売'
ws['C11'] = '20名（役員1名・正社員18名・パート1名、2026年10月時点）'
ws['C12'] = '保税蔵置場許可（東京税関長 東関第395号、～2030年11月30日）'
ws['C14'] = '=TEXT(PLハイライト!E37/1000,"#,##0;△#,##0")&"千円（2026年5月期）"'
ws['C15'] = '代表者の引退に伴う事業承継'
for r in range(3, 16):
    ws.row_dimensions[r].height = 34 if r in (5, 10) else 22
ws = wb['PLハイライト']
for r in (14, 16, 20, 21, 22, 23, 24, 25, 26, 27, 36):
    ws.row_dimensions[r].hidden = True
ws['F3'] = '26年6～7月\n（進行期）'
ungroup_cols(ws)
cw(ws, {'B': 2.35, 'C': 1.05, 'D': 1.05, 'E': 1.05, 'F': 1.05})
for c in 'CDEF':
    ws[f'{c}17'].alignment = Alignment(horizontal='right', vertical='center')
ws = wb['BSハイライト']
for r in range(4, 22):
    for c in ('C', 'F'):
        ws[f'{c}{r}'].number_format = KI
for r in range(4, 22):
    if ws[f'B{r}'].value == '貯蔵品（梱包資材）':
        ws[f'B{r}'] = '貯蔵品'
    if ws[f'B{r}'].value == '機械装置・車両・器具備品':
        ws[f'B{r}'] = '機械・車両・備品'
wb['取締役']['H5'] = '2019年3月就任。株式の100%を保有'
ws = wb['BSハイライト']; ungroup_cols(ws); cw(ws, {'B': 1.6, 'C': 0.95, 'D': 0.08, 'E': 1.45, 'F': 0.95})
ws = wb['取締役']; ungroup_cols(ws); cw(ws, {'B': 0.35, 'C': 1.2, 'D': 1.1, 'E': 1.1, 'F': 1.1, 'G': 1.3, 'H': 3.2})
ws = wb['株主']; ungroup_cols(ws); cw(ws, {'B': 0.35, 'C': 1.2, 'D': 1.1, 'E': 1.1, 'F': 1.1, 'G': 1.0, 'H': 3.6})
wb['不動産(賃借) ']['B3'] = '区分'
ws = wb['設備']
ws['K2'] = '備考'
for r in range(3, 14):
    ws[f'F{r}'].number_format = '0'; ws[f'G{r}'].number_format = '0'
    ws[f'I{r}'].number_format = KI; ws[f'J{r}'].number_format = KI
cw(ws, {'D': 2.7, 'K': 3.4})
for nm, cell in (('BS(借方)', 'G4'), ('BS (貸方)', 'G4'), ('PL', 'K3'), ('SGA', 'K3')):
    wb[nm][cell] = '26年7月\n（進行期）'
for c in range(2, 13):
    v_ = wb['CR'].cell(5, c).value
    if isinstance(v_, str) and '進行期' in v_:
        wb['CR'].cell(5, c, '26年7月\n（進行期）')

write_paste_index(wb['ルール'], REG, start_row=17)
wb.save(OUT)
print('saved', OUT, len(REG), 'ranges')
