"""株式会社鳥塚 各社意向表明書 比較表の作成スクリプト。

過去案件（タビュラ株式会社）の比較表を書式の型として読み込み、
タイトル・列見出し・項目・スコア欄の書式を引き継いで本件の比較表を組む。

使い方:
    python3 build_loi_comparison.py <タビュラ比較表.xlsx> <出力先.xlsx>

スコアは各項目で売手（鳥塚社長・兼子副社長）にとって有利な順に 1〜3（同順位あり、
タビュラ表と同じく密な順位付け）。合計が小さいほど売手に有利。「-」は採点対象外。
"""
import copy
import math
import sys
import unicodedata

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side

SRC, OUT = sys.argv[1], sys.argv[2]

# ---------------------------------------------------------------- 内容
TITLE = "【比較表】株式会社鳥塚御中_各社意向表明書"
DISCLAIMER = "※本表は当社の比較項目に基づくものです。最終的なご判断は売主様の経営陣にてお決めください。"
# 受領（書面日付）順
BIDDERS = ["株式会社創桐", "株式会社ストラウト", "リージョナルフィッシュ株式会社"]

# (項目名, scored, [(本文, スコア) x 3])  scored=False の行はスコア「-」
ROWS = [
    ("買手概要", False, [
        ("住宅用基礎鉄筋の製造販売\n（兵庫県／従業員83名）", "-"),
        ("陸上養殖・養殖場の経営改善支援\n（沖縄県／社員10名）", "-"),
        ("水産物の品種改良・陸上養殖\n（京都府／社員135名）", "-"),
    ]),
    ("株式譲受の形態", False, [
        ("200株（発行済株式全株）\n※一部再譲渡（20〜50％）の協議可", "-"),
        ("200株（発行済株式全株）", "-"),
        ("200株（発行済株式全株）", "-"),
    ]),
    ("株式譲受対価", True, [
        ("20,000,000円\n（DD後に調整）", 1),
        ("20,000,000円", 1),
        ("15,000,000円", 2),
    ]),
    ("事業用不動産\n（社長個人名義）", True, [
        ("約50,000,000円\n（買収後に取得を検討）", 2),
        ("50,000,000〜60,000,000円\n（実行と同時に取得）", 1),
        ("金額未提示\n（時価で協議）", 3),
    ]),
    ("役員借入金\n（31,300千円）", True, [
        ("30,000千円を実行後に返済", 2),
        ("返済なし（会社に存続）", 3),
        ("実行時に返済", 1),
    ]),
    ("合計金額\n（株式・不動産・借入金）", True, [
        ("約100,000,000円", 1),
        ("70,000,000〜80,000,000円", 2),
        ("46,300,000円＋不動産対価", 3),
    ]),
    ("本件後の経営体制", True, [
        ("現行体制を維持\n（兼子副社長は取締役）", 2),
        ("現行体制を維持", 1),
        ("現行体制を維持", 1),
    ]),
    ("役員派遣", False, [
        ("有\n（山本会長が取締役CFO兼CSOに就任）", "-"),
        ("協議事項", "-"),
        ("協議事項", "-"),
    ]),
    ("報酬内容", True, [
        ("現状と同等額\n（段階的な増額を目指す）", 1),
        ("現状と同等額\n（退職慰労金なし）", 2),
        ("現状と同等額\n（退職慰労金なし）", 2),
    ]),
    ("その他役員・従業員", True, [
        ("監査役は退任、その他役員は協議\n従業員は現行条件を維持", 2),
        ("監査役は退任、統括部長は継続\n従業員は現状以上の条件を維持", 1),
        ("監査役は退任、統括部長は継続\n従業員は現状以上の条件を維持", 1),
    ]),
    ("連帯保証・担保の解除", True, [
        ("解除に向け協議", 2),
        ("実行後、解除に最大限努力", 1),
        ("実行後、解除に最大限努力", 1),
    ]),
    ("金融機関対応", False, [
        ("前提条件なし", "-"),
        ("金融機関の了解が実行条件\n（中小企業活性化協議会で再構築）", "-"),
        ("前提条件なし", "-"),
    ]),
    ("デューデリジェンス", False, [
        ("財務・税務・法務・事業", "-"),
        ("財務・法務・不動産・事業", "-"),
        ("財務・法務・不動産・事業", "-"),
    ]),
    ("想定スケジュール\n(決済予定日)", True, [
        ("2027年2月中旬", 1),
        ("2027年3月下旬", 3),
        ("2027年3月中旬", 2),
    ]),
]

NOTES_LABEL = "留意点"
NOTES = [
    "・価格はDD後に調整する前提\n・不動産取得・借入金返済の時期は未定",
    "・役員借入金は返済されない\n・実行には金融機関の了解が必要",
    "・株式対価が最も低い\n・不動産の価格が未提示",
]
FOOTNOTE = "※スコアは売主様に有利な順に1〜3（合計が小さいほど有利）。「-」は採点対象外。"

# ---------------------------------------------------------------- 書式
tpl = openpyxl.load_workbook(SRC).active
wb = openpyxl.load_workbook(SRC)
ws = wb.active

for rng in list(ws.merged_cells.ranges):
    ws.unmerge_cells(str(rng))
for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, 40), max_col=12):
    for c in row:
        c.value = None
        c.style = "Normal"


def put(dst, src_ref, value=None, **align):
    s = tpl[src_ref]
    dst.font = copy.copy(s.font)
    dst.fill = copy.copy(s.fill)
    dst.border = copy.copy(s.border)
    dst.alignment = copy.copy(s.alignment)
    dst.number_format = s.number_format
    if align:
        a = copy.copy(dst.alignment)
        dst.alignment = Alignment(
            horizontal=align.get("horizontal", a.horizontal),
            vertical=align.get("vertical", a.vertical),
            wrap_text=align.get("wrap_text", a.wrap_text),
            indent=align.get("indent", a.indent),
        )
    if value is not None:
        dst.value = value


def set_right(cell, style):
    b = cell.border
    cell.border = Border(left=b.left, right=Side(style=style), top=b.top, bottom=b.bottom)


def set_font_size(cell, sz):
    f = copy.copy(cell.font)
    cell.font = Font(name=f.name, sz=sz, b=f.b, i=f.i, color=f.color, scheme=f.scheme,
                     family=f.family, charset=f.charset)


TXT = ["C", "E", "G"]
SCR = ["D", "F", "H"]
W_LABEL, W_TXT, W_SCR = 32, 46.6, 8.6
BODY_PT, LABEL_PT = 14, 14

for col, w in {"A": 5.25, "B": W_LABEL, "C": W_TXT, "D": W_SCR, "E": W_TXT,
               "F": W_SCR, "G": W_TXT, "H": W_SCR, "I": 3}.items():
    ws.column_dimensions[col].width = w
for col in ("J", "K"):
    ws.column_dimensions[col].width = 8.43


def disp_w(s):
    return sum(2 if unicodedata.east_asian_width(ch) in "WFA" else 1 for ch in s)


def lines(text, width_chars, pt):
    cap = width_chars * 11 / pt * 0.92  # 半角換算の1行あたり容量（余白控除）
    return sum(max(1, math.ceil(disp_w(p) / cap)) for p in text.split("\n"))


def row_height(texts_with_width, pt):
    n = max(lines(t, w, pt) for t, w in texts_with_width)
    return max(50, n * pt * 1.45 + 18)


# タイトル
put(ws["B2"], "B2", TITLE, horizontal="left")
ws.row_dimensions[2].height = 30

# 注意書き（タイトル直下）
ws["B3"] = DISCLAIMER
ws["B3"].font = Font(name=tpl["C5"].font.name, sz=12, b=True)
ws["B3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
ws.merge_cells("B3:H3")
ws.row_dimensions[3].height = 26

# 見出し行
HR = 4
put(ws[f"B{HR}"], "B4")
for t, s, name in zip(TXT, SCR, BIDDERS):
    put(ws[f"{t}{HR}"], "C4", name)
    put(ws[f"{s}{HR}"], "D4")
set_right(ws[f"H{HR}"], "medium")
ws.row_dimensions[HR].height = 30

first = HR + 1
last = first + len(ROWS) - 1
for i, (label, scored, vals) in enumerate(ROWS):
    r = first + i
    tr = 5 if r == first else (14 if r == last else 6)  # タビュラ表の上端・中段・下端の罫線
    put(ws[f"B{r}"], f"B{tr}", label, wrap_text=True, horizontal="center")
    set_font_size(ws[f"B{r}"], LABEL_PT)
    for t, s, (text, score) in zip(TXT, SCR, vals):
        put(ws[f"{t}{r}"], f"C{tr}", text, horizontal="center", wrap_text=True)
        set_font_size(ws[f"{t}{r}"], BODY_PT)
        put(ws[f"{s}{r}"], f"D{tr}", score)
    set_right(ws[f"H{r}"], "medium")
    ws.row_dimensions[r].height = row_height(
        [(label, W_LABEL)] + [(v[0], W_TXT) for v in vals], BODY_PT)

# 合計スコア
TR = last + 1
put(ws[f"B{TR}"], "B15", "合計スコア")
for t, s in zip(TXT, SCR):
    put(ws[f"{t}{TR}"], "C15", f"=SUM({s}{first}:{s}{last})")
    put(ws[f"{s}{TR}"], "D15")
    ws.merge_cells(f"{t}{TR}:{s}{TR}")
set_right(ws[f"H{TR}"], "medium")
ws.row_dimensions[TR].height = 45

# 留意点・要確認事項
NR = TR + 1
put(ws[f"B{NR}"], "B15", NOTES_LABEL)
set_font_size(ws[f"B{NR}"], LABEL_PT)
for t, s, note in zip(TXT, SCR, NOTES):
    put(ws[f"{t}{NR}"], "I15", note, horizontal="left", vertical="center", wrap_text=True, indent=1)
    set_font_size(ws[f"{t}{NR}"], BODY_PT)
    put(ws[f"{s}{NR}"], "D15")
    ws.merge_cells(f"{t}{NR}:{s}{NR}")
set_right(ws[f"H{NR}"], "medium")
ws.row_dimensions[NR].height = row_height([(n, W_TXT + W_SCR) for n in NOTES], BODY_PT)

# 注記
FR = NR + 1
ws[f"B{FR}"] = FOOTNOTE
ws[f"B{FR}"].font = Font(name=tpl["C5"].font.name, sz=11)
ws[f"B{FR}"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
ws.merge_cells(f"B{FR}:H{FR}")
ws.row_dimensions[FR].height = 22

for r in range(FR + 1, 41):
    ws.row_dimensions[r].height = None

# 印刷設定：A3横・1ページに収める
ws.print_area = f"A1:I{FR + 1}"
ws.print_title_rows = f"{HR}:{HR}"
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_A3
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.freeze_panes = f"C{HR + 1}"
ws.title = "比較表"

wb.save(OUT)
print("saved", OUT, "rows", first, "-", FR)
