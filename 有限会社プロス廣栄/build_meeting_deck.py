# -*- coding: utf-8 -*-
"""有限会社プロス廣栄御中 初回面談資料のビルドスクリプト。

ベース：三和書籍有限会社御中 ご面談資料（2026/12/04、27頁）を複製し、
  - 表紙・目次を差し替え
  - 「貴社について（事前調査）」の章（中扉＋6頁）を新設
  - 「候補先企業」の章を「想定される候補先」（類型・スキームの仮説）に差し替え
  - 類似業種のM&A事例を障害福祉（就労支援）の公表事例に差し替え、Appendixへ移動
当社紹介・今後のステップ・Appendixの定型頁はそのまま使う。

貴社情報はすべて公開情報（WAM障害福祉サービス等情報公表システム等）に基づく事前整理で、
推測は「推察／想定／仮説」、未確認は「要確認」と明記している。

    python 有限会社プロス廣栄/build_meeting_deck.py
"""
import copy
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', '.claude', 'skills', 'ma-deal-docs', 'scripts'))

from pptx import Presentation                      # noqa: E402
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR    # noqa: E402
from pptx.enum.shapes import MSO_SHAPE             # noqa: E402
from pptx.oxml.ns import qn                        # noqa: E402
from pptx.util import Inches, Pt                   # noqa: E402

from im_builder import (duplicate_slide, clear_body, set_title, set_lead, set_section,  # noqa: E402
                        textbox, rich, rect, house_table, kpi_row, timeline, lp_bar, badge,
                        strip_red_banners, fix_broken_pictures, force_white_headers,
                        NAVY, BLUE, PALE, GREY, BODY, NOTE, WHITE, JP, NUM, ACC_L)
from pptx_table import set_cell, resize_cols, expand_table, next_id, check_tables  # noqa: E402

BASE = os.path.join(HERE, '_base', '面談資料ベース_三和書籍261204.pptx')
OUT = os.path.join(HERE, '有限会社プロス廣栄御中_初回面談資料_261218.pptx')
DATE = '2026年12月18日'
SEC = '　貴社について'
SRC = ('※ 出所：独立行政法人福祉医療機構「障害福祉サービス等情報公表システム」（信州こころん、2026年7月2日公表）、'
       '同社Facebookページ、信州こころん公式サイト、伊那市観光協会、伊那谷ねっと、中日新聞等の公開情報より当社作成。'
       '面談にて内容を確認させていただきます。')

prs = Presentation(BASE)
O = list(prs.slides)                         # 元の27頁（0始まり）
LST = prs.slides._sldIdLst
SLD = {id(s): el for s, el in zip(O, list(LST))}

# ------------------------------------------------------------------ 部品（ベース頁の書式を借りる）
HEAD_EL = copy.deepcopy(next(sh for sh in O[13].shapes if sh.name == '正方形/長方形 19')._element)
TABLE_EL = copy.deepcopy(next(sh for sh in O[13].shapes if sh.has_table)._element)


def _append(slide, el):
    el = copy.deepcopy(el)
    for ext in el.iter(qn('a:extLst')):
        pass
    slide.shapes._spTree.append(el)
    el.find('.//' + qn('p:cNvPr')).set('id', str(next_id(slide) + 1))
    return next(s for s in slide.shapes if s._element is el)


def heading(slide, x, y, text, size=14):
    """ベース頁の「▌見出し」を複製して置く。"""
    sh = _append(slide, HEAD_EL)
    sh.left, sh.top = Inches(x), Inches(y)
    r = sh.text_frame.paragraphs[0].runs[0]
    r.text = text
    r.font.size = Pt(size)
    sh.width = Inches(6.0)
    return sh


def kv_table(slide, x, y, w, col_w, rows, size=10, row_h=0.36, heights=None):
    """ベース頁（候補先の法人概要）の表を複製し、ラベル列グレー・罫線のみの体裁で組む。"""
    sh = _append(slide, TABLE_EL)
    sh.left, sh.top, sh.width = Inches(x), Inches(y), Inches(w)
    t = sh.table
    resize_cols(t, col_w)
    expand_table(t, len(rows), proto=1)
    for i, row in enumerate(rows):
        t.rows[i].height = Inches((heights or {}).get(i, row_h))
        for j, v in enumerate(row):
            set_cell(t.cell(i, j), v, size=size, bold=(j == 0),
                     margins=(0.10, 0.06, 0.03, 0.03))
    return sh


def retext(shape, lines, size=None, bold=None):
    """既存図形の最初のランの書式を保ったまま本文を差し替える。"""
    tf = shape.text_frame
    p0 = tf.paragraphs[0]
    proto_r = None
    for p in tf.paragraphs:
        if p.runs:
            proto_r = copy.deepcopy(p.runs[0]._r)
            proto_p = copy.deepcopy(p._p)
            break
    for p in list(tf.paragraphs):
        p._p.getparent().remove(p._p)
    for ln in lines:
        p = copy.deepcopy(proto_p)
        for r in p.findall(qn('a:r')) + p.findall(qn('a:br')):
            p.remove(r)
        r = copy.deepcopy(proto_r)
        r.find(qn('a:t')).text = ln
        end = p.find(qn('a:endParaRPr'))
        if end is not None:
            end.addprevious(r)
        else:
            p.append(r)
        tf._txBody.append(p)
    for p in tf.paragraphs:
        for r in p.runs:
            if size:
                r.font.size = Pt(size)
            if bold is not None:
                r.font.bold = bold
    return shape


def note(slide, text, y=7.22, h=0.32, size=7.5):
    return textbox(slide, 0.49, y, 10.75, h, text, size=size, color=NOTE, line_sp=1.1)


def card(slide, x, y, w, h, head, body, head_fill=NAVY, size=9, head_h=0.36, num=None):
    rect(slide, x, y, w, h, fill=WHITE, line=GREY)
    rect(slide, x, y, w, head_h, fill=head_fill)
    textbox(slide, x + (0.42 if num else 0.10), y + 0.02, w - 0.2, head_h - 0.04, head, size=10.5,
            bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    if num:
        textbox(slide, x + 0.08, y + 0.02, 0.32, head_h - 0.04, num, size=12, bold=True,
                color=ACC_L, font=NUM, anchor=MSO_ANCHOR.MIDDLE)
    parts = []
    for k, ln in enumerate(body):
        if isinstance(ln, tuple):
            parts.append((ln[0], dict(newpara=True, size=size, bold=True, color=BLUE, space=1)))
        else:
            parts.append((ln, dict(newpara=True, size=size, space=2, line_sp=1.1)))
    rich(slide, x + 0.10, y + head_h + 0.08, w - 0.20, h - head_h - 0.12, parts)


def arrow(slide, x, y, w, h, fill=BLUE, shape=MSO_SHAPE.RIGHT_ARROW):
    sp = rect(slide, x, y, w, h, fill=fill, shape=shape)
    return sp


# ------------------------------------------------------------------ 1 表紙
s = O[0]
for sh in s.shapes:
    if sh.has_text_frame and '御中' in sh.text_frame.text:
        retext(sh, ['有限会社プロス廣栄御中'])
    elif sh.has_text_frame and '2026年' in sh.text_frame.text:
        retext(sh, [DATE])

# ------------------------------------------------------------------ 3 目次（4項目→5項目）
s = O[2]
toc = next(sh for sh in s.shapes if sh.name == 'Google Shape;259;p2')
items = ['当社について', '貴社について（事前調査）', '想定される候補先', '今後のステップ', 'Appendix']
proto_p = copy.deepcopy(toc.text_frame.paragraphs[1]._p)
while len(toc.text_frame.paragraphs) < len(items):
    toc.text_frame._txBody.append(copy.deepcopy(proto_p))
for p, t in zip(toc.text_frame.paragraphs, items):
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)
    p.runs[0].text = t
sq = [sh for sh in s.shapes if sh.name.startswith('正方形/長方形')]
sq.sort(key=lambda z: z.top)
step = sq[1].top - sq[0].top
new_sq = _append(s, sq[-1]._element)
new_sq.top = sq[-1].top + step
retext(new_sq, ['5'])
shift = Inches(0.39)
for z in sq + [new_sq]:
    z.top = z.top - shift
toc.top = toc.top - shift
toc.height = toc.height + step

# ------------------------------------------------------------------ 新しい中扉「貴社について」
div = duplicate_slide(prs, 12, after=len(prs.slides) - 1)
for sh in div.shapes:
    if sh.has_text_frame and '候補先' in sh.text_frame.text:
        retext(sh, ['貴社について（事前調査）'])


def new_page(title, lead, section=SEC):
    sl = duplicate_slide(prs, 13, after=len(prs.slides) - 1)
    clear_body(sl)
    set_title(sl, title)
    set_lead(sl, lead)
    set_section(sl, section)
    return sl


# ------------------------------------------------------------------ P 会社概要
p1 = new_page('会社概要',
              '1971年設立。印刷・出版を祖業とし、障害福祉（就労継続支援B型）を軸に飲食・農林・宿泊へと'
              '事業を広げてきた、伊那市の地域密着企業と理解しております')
heading(p1, 0.49, 1.62, '基本情報（公開情報より）')
kv_table(p1, 0.49, 1.98, 6.55, [1.45, 5.10], [
    ['商号', '有限会社プロス廣栄（「プロス広栄」表記の掲載もあり）'],
    ['本店所在地', '長野県伊那市東春近9264番地2'],
    ['設立', '1971年10月15日（業歴55年）'],
    ['代表者', '代表取締役　伊藤 岬'],
    ['法人番号', '5100002033223'],
    ['事業内容', '①印刷・出版（祖業）\n②障害福祉サービス（就労継続支援B型）\n③飲食（そば処）・農業・山林整備\n④宿泊（内容は要確認）'],
    ['事業所', '信州こころん（就労継続支援B型・定員20名）\n※同一敷地で「そば処こころん」を営業'],
    ['職員数', '福祉事業所の職員 延べ15名（常勤換算8.4名）\n※法人全体の従業員数は要確認'],
    ['資本金・業績', '要確認（決算書ご提供後に整理いたします）'],
], size=10, row_h=0.42, heights={5: 1.00, 6: 0.62, 7: 0.62})

heading(p1, 7.32, 1.62, '沿革（公開情報より）')
hist = [
    ('1971年10月', '有限会社として設立\n印刷・出版業を開始'),
    ('2010年11月', '就労継続支援B型「信州こころん」\n開所・事業者指定（伊那市東春近）'),
    ('2016年11月', '障害福祉サービス事業者\n指定更新'),
    ('時期要確認', '飲食（そば処こころん）・農園・\n山林整備・宿泊事業へ展開'),
    ('2025年11月', '開所15周年\n施設まつり・新そば祭りを開催'),
]
y0 = 2.02
rect(p1, 7.62, y0 + 0.18, 0.03, 0.98 * (len(hist) - 1), fill=PALE)
for i, (d, t) in enumerate(hist):
    yy = y0 + i * 0.98
    rect(p1, 7.53, yy + 0.08, 0.21, 0.21, fill=WHITE if d == '時期要確認' else BLUE, line=BLUE, lw=1.5,
         shape=MSO_SHAPE.OVAL)
    textbox(p1, 7.88, yy + 0.04, 3.3, 0.25, d, size=10, bold=True, color=NAVY)
    textbox(p1, 7.88, yy + 0.32, 3.4, 0.55, t, size=9, color=BODY, line_sp=1.1)
note(p1, SRC + '職員数は情報公表システムの職種別実人数の合計（兼務による重複を含む可能性あり）。')

# ------------------------------------------------------------------ P 事業概要
p2 = new_page('事業概要',
              '障害福祉（就労継続支援B型）を中核に、その生産活動として飲食・農業・山林整備を一体で運営する'
              '「農福連携・地域循環型」の事業モデルと推察しております')
heading(p2, 0.49, 1.62, '事業ポートフォリオ（公開情報からの整理）')
# 中核
rect(p2, 0.49, 2.02, 6.10, 1.55, fill=PALE, line=BLUE, lw=1.25)
textbox(p2, 0.66, 2.10, 5.8, 0.30, '中核事業（と推察）　障害福祉サービス', size=10, bold=True, color=BLUE)
textbox(p2, 0.66, 2.40, 5.8, 0.40, '就労継続支援B型「信州こころん」', size=16, bold=True, color=NAVY)
textbox(p2, 0.66, 2.86, 5.8, 0.65,
        '2010年11月開所・定員20名。障がいのある方に就労の機会と訓練を提供し、'
        '国保連・市町村から障害福祉サービス等報酬を受け取る。生産活動の売上は利用者の工賃として支払う方針',
        size=9, color=BODY, line_sp=1.15)
# 生産活動 3枚
acts = [('飲食', 'そば処こころん', '高遠産そば粉の手打ち蕎麦、自家野菜の天ぷら・小料理'),
        ('農業・園芸', 'こころん農園', '野菜・きのこを栽培し、販売・給食・店舗で活用'),
        ('山林整備', '林産物・作業受託', '山林整備、薪・きのこ原木の販売、庭木の剪定')]
for i, (k, h, b) in enumerate(acts):
    x = 0.49 + i * 2.07
    rect(p2, x, 3.83, 1.96, 1.42, fill=WHITE, line=GREY)
    rect(p2, x, 3.83, 1.96, 0.05, fill=BLUE)
    textbox(p2, x + 0.10, 3.94, 1.8, 0.22, k, size=8.5, bold=True, color=BLUE)
    textbox(p2, x + 0.10, 4.17, 1.8, 0.28, h, size=11, bold=True, color=NAVY)
    textbox(p2, x + 0.10, 4.50, 1.78, 0.70, b, size=8.5, color=BODY, line_sp=1.1)
textbox(p2, 0.49, 3.60, 6.1, 0.22, '▼ B型事業所の生産活動（利用者の作業）として運営', size=8.5, bold=True,
        color=NOTE, align=PP_ALIGN.CENTER)
# その他事業
for i, (h, b) in enumerate([('印刷・出版（祖業）', '電話帳上は「印刷会社・出版社」として登録。現在の稼働状況・売上規模は要確認'),
                            ('宿泊', '同社Facebookで「宿泊事業も展開」と紹介。施設名・規模・運営形態は要確認')]):
    x = 0.49 + i * 3.10
    rect(p2, x, 5.45, 3.0, 1.10, fill=WHITE, line=GREY, lw=0.75)
    textbox(p2, x + 0.12, 5.52, 2.8, 0.26, h, size=10.5, bold=True, color=NAVY)
    textbox(p2, x + 0.12, 5.82, 2.78, 0.70, b, size=8.5, color=BODY, line_sp=1.1)
textbox(p2, 0.49, 6.62, 6.1, 0.30, '※ 各事業の売上構成・利益構成は要確認（面談でお伺いしたい事項）', size=8.5,
        color=NOTE)

# 右：収益構造（仮説）
heading(p2, 6.92, 1.62, '収益構造（仮説）')
rect(p2, 6.92, 2.02, 4.32, 4.90, fill=WHITE, line=NAVY, lw=1.0)
textbox(p2, 7.07, 2.12, 4.0, 0.25, 'B型事業所のお金の流れ（一般的な制度設計）', size=9.5, bold=True, color=NAVY)
flows = [
    ('A　障害福祉サービス等報酬', '国保連・市町村 → 法人',
     '利用者数×日数×基本報酬（平均工賃月額の区分で決まる）＋各種加算。職員人件費・運営費の原資＝法人の利益の源泉'),
    ('B　生産活動収入', 'そば・野菜・薪等の売上 → 利用者',
     '必要経費を除き利用者の工賃として支払う（会計上も区分）。工賃水準が上がるほどAの基本報酬区分も上がる'),
]
for i, (h, sub, b) in enumerate(flows):
    yy = 2.45 + i * 1.95
    rect(p2, 7.07, yy, 4.02, 0.38, fill=NAVY if i == 0 else BLUE)
    textbox(p2, 7.17, yy + 0.04, 3.9, 0.30, h, size=10.5, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    textbox(p2, 7.12, yy + 0.45, 3.95, 0.24, sub, size=9, bold=True, color=BLUE)
    textbox(p2, 7.12, yy + 0.72, 3.95, 1.05, b, size=9, color=BODY, line_sp=1.15)
rect(p2, 7.07, 6.12, 4.02, 0.68, fill=PALE)
textbox(p2, 7.15, 6.17, 3.88, 0.60,
        '→ 高い工賃（＝生産活動の売上力）が、報酬単価と利用者の集まりやすさの両面で法人収益を支える構造と推察',
        size=8.5, bold=True, color=NAVY, line_sp=1.1)
note(p2, SRC)

# ------------------------------------------------------------------ P 事業詳細①（サービス概要）
p3 = new_page('事業詳細①　就労継続支援B型「信州こころん」',
              '定員20名に対し利用実人員20名（登録25名）と充足しており、上伊那8市町村から送迎車3台で'
              '受け入れる、開所16年目の事業所です')
heading(p3, 0.49, 1.62, 'サービス概要')
kv_table(p3, 0.49, 1.98, 6.55, [1.55, 5.00], [
    ['事業所番号', '2010900112（就労継続支援B型・従たる事業所なし）'],
    ['開所・指定', '2010年11月1日（直近の指定更新 2016年11月1日）'],
    ['利用定員', '20名（利用実人員20名／登録者25名※）'],
    ['営業日・時間', '月〜土 9:30〜15:00（土曜は隔週）／日曜・祝日休み\n利用時間 10:00〜14:30（休憩：午前・午後各15分、昼1時間）'],
    ['対象・地域', '障害種別は定めず／上伊那圏域8市町村（伊那市・駒ヶ根市・辰野町・\n箕輪町・南箕輪村・宮田村・飯島町・中川村）'],
    ['送迎・食事', '送迎あり（送迎車3台）／昼食提供あり（利用者負担340円/日）'],
    ['協力医療機関', 'こころの医療センター駒ヶ根・神山内科医院'],
    ['平均工賃月額', '40,073円（全国平均24,141円の約1.7倍）'],
    ['生産活動', '農業・園芸、山林整備、飲食（蕎麦）'],
], size=9, row_h=0.37, heights={3: 0.58, 4: 0.58})

heading(p3, 7.32, 1.62, '職員体制')
house_table(p3, 7.32, 2.02, 3.92, [1.9, 1.0, 1.0], [
    ['職種', '実人数', '常勤換算'],
    ['サービス管理責任者', '1', '1.0'],
    ['職業指導員', '6', '3.2'],
    ['生活支援員', '2', '1.3'],
    ['栄養士', '1', '0.2'],
    ['調理員', '1', '0.8'],
    ['事務員', '1', '0.3'],
    ['その他の職員', '3', '1.6'],
    ['合計', '15', '8.4'],
], row_h=0.25, head_h=0.27, size=9, bold_rows=(8,),
    fills={('row', 8): PALE})
rect(p3, 7.32, 4.42, 3.92, 2.55, fill=WHITE, line=NAVY, lw=1.0)
rich(p3, 7.44, 4.52, 3.70, 2.40, [
    ('≪人員・資格≫', dict(size=9.5, bold=True, color=NAVY, space=1)),
    ('常勤の社会福祉士1名。福祉・介護職員の常勤換算4.5名、職員1人当たり利用者4.4名',
     dict(newpara=True, size=9, space=6, line_sp=1.15)),
    ('≪支援の仕組み≫', dict(newpara=True, size=9.5, bold=True, color=NAVY, space=1)),
    ('毎日の個別面談と実績記録、6か月ごとのアセスメント・個別支援計画の更新、'
     '週1回のサービス見直し会議、相談支援専門員・主治医との定期会議',
     dict(newpara=True, size=9, space=6, line_sp=1.15)),
    ('≪お伺いしたい点≫', dict(newpara=True, size=9.5, bold=True, color=BLUE, space=1)),
    ('サービス管理責任者の後任体制、報酬区分・加算の取得状況、利用希望の待機状況（要確認）',
     dict(newpara=True, size=9, space=2, line_sp=1.15)),
])
note(p3, '※ 出所：独立行政法人福祉医療機構「障害福祉サービス等情報公表システム」（2026年7月2日公表）。'
         '登録者数は伊那谷ねっと（2025年11月）の報道。全国平均は厚生労働省「令和6年度工賃（賃金）の実績について」の就労継続支援B型の平均工賃月額。'
         '職員数は職種別実人数の合計（兼務による重複を含む可能性あり）。')

# ------------------------------------------------------------------ P 事業詳細②（生産活動）
p4 = new_page('事業詳細②　生産活動（そば処・農園・山林）',
              '飲食・農業・山林整備という性格の異なる作業を自前で持ち、利用者の適性に合った仕事と、'
              '工賃の原資となる売上を同時に生み出しています')
cards = [
    ('01', 'そば処こころん', [('飲食'),
     '高遠産のそば粉で打つ手打ち蕎麦と、自家農園の旬の野菜を使った天ぷら・小料理',
     '店内から中央アルプスを一望。利用者が調理・接客を担当',
     '昼営業（11:30〜14:00）。定休日は掲載媒体により相違あり（要確認）']),
    ('02', 'こころん農園', [('農業・園芸'),
     '野菜・きのこを栽培。野沢菜・羽広かぶ等を祭りや店頭で販売',
     '収穫物は事業所の給食とそば処の食材にも活用し、食材の内製化と販売の両面で活用']),
    ('03', '山林整備・林産物', [('山林・作業受託'),
     '山林整備、薪の販売、きのこの原木販売',
     '庭木の剪定作業など地域からの作業受託、出張販売も実施']),
    ('04', '木工・手芸', [('ものづくり'),
     '利用者手作りの木工製品・手芸作品を製作し、施設まつり等で販売',
     '軽作業を希望する利用者の受け皿']),
]
cw, gap = 2.60, 0.11
for i, (n, h, body) in enumerate(cards):
    x = 0.49 + i * (cw + gap)
    rect(p4, x, 1.62, cw, 2.42, fill=WHITE, line=GREY)
    rect(p4, x, 1.62, cw, 0.62, fill=NAVY)
    badge(p4, x + 0.10, 1.70, 0.46, n, size=11)
    textbox(p4, x + 0.64, 1.66, cw - 0.7, 0.22, body[0], size=8.5, bold=True, color=ACC_L)
    textbox(p4, x + 0.64, 1.88, cw - 0.7, 0.32, h, size=13, bold=True, color=WHITE)
    parts = []
    for k, ln in enumerate(body[1:]):
        parts.append(('・' + ln, dict(newpara=True, size=9.5, space=4, line_sp=1.15)))
    rich(p4, x + 0.12, 2.34, cw - 0.24, 1.68, parts)

# 地域循環の図
lp_bar(p4, 0.49, 4.18, 10.75, '地域の中で回る仕組み（公開情報からの整理）')
flow = [('山林', '整備・薪・原木'), ('農園', '野菜・きのこ'), ('そば処・給食', '調理・接客'),
        ('地域・観光客', '購入・来店'), ('利用者の工賃', '月額40,073円')]
bw, ag = 1.78, 0.46
for i, (h, b) in enumerate(flow):
    x = 0.62 + i * (bw + ag)
    rect(p4, x, 4.68, bw, 0.78, fill=PALE if i < 4 else BLUE, line=None)
    textbox(p4, x, 4.74, bw, 0.30, h, size=11, bold=True, color=NAVY if i < 4 else WHITE,
            align=PP_ALIGN.CENTER)
    textbox(p4, x, 5.06, bw, 0.30, b, size=9, color=BODY if i < 4 else WHITE, align=PP_ALIGN.CENTER)
    if i < len(flow) - 1:
        arrow(p4, x + bw + 0.09, 4.94, 0.28, 0.26, fill=BLUE)
textbox(p4, 0.49, 5.56, 10.75, 0.40,
        '地域行事：毎秋「新そば祭り」・施設まつりを開催（2025年で開所15周年）。地元紙・地域メディアで継続的に報道され、'
        '伊那市観光協会のサイトにも「福祉施設が運営するお蕎麦やさん」として掲載',
        size=9, color=BODY, line_sp=1.1)
heading(p4, 0.49, 6.10, '面談で確認させていただきたい数値', size=12)
house_table(p4, 0.49, 6.42, 10.75, [1, 1, 1, 1], [
    ['そば処こころん', 'こころん農園', '山林整備・林産物', '生産活動全体'],
    ['席数・来客数・客単価：要確認', '面積・所有形態：要確認', '面積・所有／受託の別：要確認', '生産活動収入・工賃支払総額：要確認'],
], row_h=0.28, head_h=0.26, size=9, aligns=[PP_ALIGN.CENTER] * 4)
note(p4, '※ 出所：信州こころん公式サイト（「飲食・農産物・雑貨販売等の収益はすべて利用者の工賃として支払う」旨の記載あり）、'
         '伊那市観光協会、伊那谷ねっと、中日新聞、障害福祉サービス等情報公表システム。', y=7.26, h=0.25)

# ------------------------------------------------------------------ P 強み
p5 = new_page('貴社の強み（当社の見立て）',
              '業歴55年の地域基盤、16年の運営実績、全国平均の約1.7倍の工賃水準が、'
              '候補先にとっての主な評価ポイントになると考えております')
kpi_row(p5, 1.60, [('55', '年', '業歴（1971年設立）'),
                   ('16', '年目', '福祉事業の運営（2010年11月開所）'),
                   ('1.7', '倍', '平均工賃 40,073円／全国平均 24,141円'),
                   ('100', '％', '定員充足（利用実人員20名／定員20名）')],
        x=0.49, w=10.75, h=1.15, big_size=32)
st = [
    ('1', '高い工賃水準',
     ['平均工賃月額40,073円は全国平均（令和6年度 24,141円）の約1.7倍',
      'B型の基本報酬は平均工賃月額の区分で決まるため、報酬単価の面でも有利と推察（算定区分は要確認）']),
    ('2', '安定した利用者基盤',
     ['定員20名に対し利用実人員20名、登録25名',
      '上伊那8市町村をカバーする送迎網（送迎車3台）と昼食提供で、通いやすさを確保']),
    ('3', '多様な生産活動',
     ['飲食店舗・農園・山林整備を自社で運営し、外部の下請作業に依存しない',
      '適性の異なる利用者を受け入れられ、食材の内製化で原価も抑制']),
    ('4', '地域の信頼・知名度',
     ['新そば祭り等の地域行事、観光協会掲載、地元メディアでの継続的な報道',
      '協力医療機関（こころの医療センター駒ヶ根等）・相談支援専門員との連携体制']),
    ('5', '指定事業所の価値',
     ['新規の指定取得には人員・設備基準の充足と相応の準備期間が必要',
      '既存事業所の承継は候補先にとって「時間を買う」価値があると考えます（地域の指定方針は要確認）']),
]
cw, gap = 2.07, 0.10
for i, (n, h, body) in enumerate(st):
    x = 0.49 + i * (cw + gap)
    card(p5, x, 2.95, cw, 2.55, h, ['・' + b for b in body], num=n, size=10, head_h=0.42)
rect(p5, 0.49, 5.82, 10.75, 1.10, fill=NAVY)
textbox(p5, 0.70, 5.90, 6.0, 0.26, '候補先にとっての意味（当社の評価）', size=10.5, bold=True, color=ACC_L)
for i, t in enumerate(['障害福祉への新規参入・エリア拡大を\n立上げリスクなく実現できる',
                       '工賃を高める生産活動のノウハウを\n他拠点へ横展開できる',
                       '地域に根差したブランドと人材を\nそのまま引き継げる']):
    x = 0.70 + i * 3.52
    textbox(p5, x, 6.24, 0.3, 0.5, '✓', size=15, bold=True, color=ACC_L)
    textbox(p5, x + 0.30, 6.26, 3.15, 0.60, t, size=10.5, bold=True, color=WHITE, line_sp=1.1)
note(p5, '※ 全国平均は厚生労働省「令和6年度工賃（賃金）の実績について」。貴社の数値は障害福祉サービス等情報公表システム（2026年7月2日公表）による。'
         '強みは公開情報に基づく当社の見立てであり、面談・資料のご提供を踏まえて更新いたします。', y=7.20)

# ------------------------------------------------------------------ P 本日お伺いしたい事項
p6 = new_page('本日お伺いしたい事項',
              'より精度の高い候補先のご提案と株式価値の試算に向けて、以下の点をお伺いできれば幸いです')
house_table(p6, 0.49, 1.62, 10.75, [1.45, 5.30, 4.00], [
    ['区分', 'お伺いしたい事項', '背景（候補先の関心・検討への影響）'],
    ['ご意向', '・ご検討の背景、ご希望の時期\n・譲渡の範囲（会社全体か、福祉事業のみか）\n・ご勇退の時期、譲渡後の関わり方のご希望',
     '譲渡範囲によりスキーム（株式譲渡／事業譲渡・会社分割）と候補先の顔ぶれが変わります'],
    ['事業構成', '・事業別の売上・利益（福祉／飲食／農林／印刷・出版／宿泊）\n・印刷・出版、宿泊事業の現状と今後の方針',
     '福祉事業の収益力が株式価値の中心になると想定。周辺事業の位置付けを整理します'],
    ['福祉事業', '・基本報酬の算定区分、加算の取得状況\n・利用希望者の待機状況、利用者の年齢構成\n・実地指導の指摘事項の有無',
     '候補先は報酬の持続性と運営の適正性（返還リスク）を重視します'],
    ['人員・組織', '・従業員数（正社員・パート）、平均年齢、勤続年数\n・サービス管理責任者・キーパーソンの継続意向',
     'サービス管理責任者の配置は指定の要件。承継後の体制が最重要の確認事項です'],
    ['資産・財務', '・土地・建物・農園・山林・店舗の所有者（会社／個人）と担保の状況\n・借入金、代表者保証、直近3期の決算書',
     '不動産の名義と借入・保証の整理は、譲渡対価とスキームに直結します'],
], row_h=0.88, head_h=0.32, size=10)
rect(p6, 0.49, 6.55, 10.75, 0.52, fill=PALE)
textbox(p6, 0.65, 6.60, 10.45, 0.45,
        '決算書（直近3期）をご提供いただければ、秘密保持のうえで株式価値の簡易試算と、具体的な候補先のご提案を無料で行います。',
        size=10, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)

# ------------------------------------------------------------------ 候補先の章（中扉・2頁）を差し替え
for sh in O[12].shapes:
    if sh.has_text_frame and '候補先' in sh.text_frame.text:
        retext(sh, ['想定される候補先について'])

s = O[13]                                     # 法人概要 → 想定される候補先像
set_title(s, '想定される候補先像（仮説）')
set_lead(s, '障害福祉を多拠点展開する事業者に加え、地域の医療・介護グループ、農業・食品の事業者、'
            '異業種の上場企業など、複数の業種からの関心が想定されます')
set_section(s, '　想定される候補先')
for sh in list(s.shapes):
    if sh.has_table:
        sh._element.getparent().remove(sh._element)
    elif sh.name == '正方形/長方形 19':
        retext(sh, ['候補先の類型と想定する狙い'])
        sh.width = Inches(4.0)
house_table(s, 0.49, 2.30, 10.75, [2.65, 3.90, 4.20], [
    ['候補先の類型', '想定される譲受の目的', '貴社との相乗効果（想定）'],
    ['① 障害福祉サービスを多拠点展開する事業者（上場・中堅）',
     '長野県・上伊那エリアへの進出\n就労系サービスのラインナップ拡充',
     '高工賃を生む生産活動のノウハウを他拠点へ展開\n既存の送迎網・利用者基盤を活用'],
    ['② 長野県内の医療・介護・福祉グループ',
     '地域包括的なサービス網の拡充\n障害福祉分野への参入',
     '協力医療機関との連携実績、人材・送迎車両の相互活用'],
    ['③ 農業・食品・林業の事業者（農福連携）',
     '農作業・山林整備の担い手確保\n農産物・林産物の生産拡大',
     '農園・山林整備の作業体制、そば処による地域での販路'],
    ['④ 社会的価値・ESGを重視する異業種の上場企業',
     '障害福祉への新規参入、障害者雇用・地域貢献の推進',
     '既存の指定事業所の承継で立上げ期間とリスクを回避\n（公表事例：Appendix「類似業種のM&A事例」）'],
], row_h=0.92, head_h=0.34, size=10.5)
note(s, '※ 特定の候補先を示すものではなく、公開情報と当社の知見に基づく想定です。具体的な候補先は、'
        '秘密保持契約の締結後に貴社のご意向を踏まえてご提案いたします（貴社名は同意なく開示いたしません）。', y=6.95)

s = O[14]                                     # 譲受意向 → 想定スキーム
set_title(s, '想定されるスキーム（仮説）')
set_lead(s, '障害福祉の指定は法人単位のため、指定と雇用をそのまま引き継げる株式譲渡が基本線と考えます。'
            '事業を絞る場合は、譲受側での新規指定を前提に日程を設計します')
set_section(s, '　想定される候補先')
boxes = {}
for sh in list(s.shapes):
    if sh.name == '正方形/長方形 19':
        retext(sh, ['スキームと譲渡対価の考え方'])
        sh.width = Inches(4.0)
    elif sh.name in ('正方形/長方形 1', '正方形/長方形 2', '正方形/長方形 6'):
        boxes[sh.name] = (sh.left / 914400, sh.top / 914400, sh.width / 914400, sh.height / 914400)
        sh._element.getparent().remove(sh._element)
heads = {'正方形/長方形 10': '株式譲渡（会社全体）', '正方形/長方形 11': '事業譲渡・会社分割', '正方形/長方形 7': '譲渡対価の考え方'}
for sh in s.shapes:
    if sh.name in heads:
        retext(sh, [heads[sh.name]], size=13)
        sh.width = Inches(2.60)
        sh.left = sh.left - Inches(0.19)
# 背面の水色の箱を少し下へ伸ばし、本文を入れる
bodies = [
    ('正方形/長方形 1', [
        ('当社推奨（基本線）', 'h'),
        '会社ごと承継するため、事業所の指定・雇用・取引契約は原則そのまま継続', '',
        '代表者変更等の届出で足り、利用者・職員への影響が最小', '',
        '譲渡対価はオーナー様個人が受領（創業者利益の確保・個人保証の解除）', '',
        '印刷・出版、宿泊等の周辺事業や不動産も一括で整理']),
    ('正方形/長方形 2', [
        ('福祉事業のみを切り出す場合', 'h'),
        '福祉・飲食・農林を譲渡し、他の事業や不動産を手元に残す選択肢', '',
        '障害福祉の指定は承継されず、譲受側で新規指定の取得が必要（所管庁への事前相談が前提）', '',
        '指定の空白期間を生じない日程設計、職員の転籍、利用契約の巻き直しが必要']),
    ('正方形/長方形 6', [
        ('主な算定方法', 'h'),
        '年買法：時価純資産＋営業権（利益×年数）', '',
        'EV/EBITDAマルチプル法：EBITDA×倍率±ネットキャッシュ', '',
        '論点：福祉事業の正常収益力、土地・建物・山林の名義と評価、役員報酬・役員借入の整理', '',
        '→ 決算書3期分のご提供で簡易試算が可能']),
]
for name, lines in bodies:
    x, y, w, h = boxes[name]
    parts = []
    for ln in lines:
        if isinstance(ln, tuple):
            parts.append((ln[0], dict(newpara=True, size=10, bold=True, color=BLUE, space=4)))
        elif ln == '':
            continue
        else:
            parts.append(('▍' + ln, dict(newpara=True, size=10.5, space=12, line_sp=1.15)))
    rich(s, x + 0.14, y + 0.42, w - 0.28, h - 0.5, parts)
note(s, '※ スキームは公開情報に基づく仮説です。障害福祉サービスの指定・届出の取扱いは所管庁（長野県・伊那市）に確認のうえ設計します。'
        '税務上の取扱いは税理士等の専門家と確認いたします。', y=7.02)

# ------------------------------------------------------------------ 準備資料：障害福祉向けに1点差し替え
for sh in O[19].shapes:
    if sh.has_text_frame and sh.text_frame.text == '許認可証':
        retext(sh, ['指定通知書', '・許認可証'])

# ------------------------------------------------------------------ 類似業種のM&A事例（Appendixへ移動）
s = O[11]
set_title(s, '貴社の類似業種（障害福祉・就労支援）におけるM&A事例')
for sh in list(s.shapes):
    if sh.shape_type == 13:                    # 前案件の画像（ロゴ・雑誌）を除去
        sh._element.getparent().remove(sh._element)
    elif sh.name == 'テキスト ボックス 9':
        retext(sh, ['▼譲受企業', 'JPN / 東証グロース / 9271', '和心', '',
                    '▼譲渡企業', 'JPN / 神奈川県 / 障害福祉（就労継続支援B型）/ 未上場', 'WALA'])
    elif sh.name == 'テキスト ボックス 13':
        retext(sh, ['▼譲受企業', 'JPN / 東証スタンダード / 5856', 'エルアイイーエイチ', '',
                    '▼譲渡企業', 'JPN / 千葉県 / 障害福祉（就労継続支援A型・就労移行支援）/ 未上場',
                    'MAGパートナーズ'])
cases = {
    'Rectangle 1#0': '和心は、川崎市で就労継続支援B型事業所を運営するWALAの株式を取得し、子会社化する'
                     '基本合意を2024年10月31日に公表（株式譲渡契約の締結・実行は同年12月1日予定）。'
                     '取得価額は非公表。上場企業としての社会的責任の遂行と、既存の和雑貨販売事業との'
                     'シナジーを狙いとする。',
    'Rectangle 1#1': 'エルアイイーエイチは、千葉県松戸市で就労継続支援A型・就労移行支援事業所等（千葉県・神奈川県で計4施設）を'
                     '運営するMAGパートナーズを、簡易株式交換により完全子会社化することを2024年9月24日に公表。'
                     '対価として普通株式12,960,000株（375百万円相当）を交付し、新たに障害者就労支援事業へ参入した。',
}
rects = [sh for sh in s.shapes if sh.name == 'Rectangle 1']
rects.sort(key=lambda z: z.top)
for k, sh in enumerate(rects):
    retext(sh, [cases[f'Rectangle 1#{k}']], size=9.5)
    sh.width = Inches(6.2)
for sh in s.shapes:
    if sh.name in ('テキスト ボックス 9', 'テキスト ボックス 13'):
        sh.width = Inches(6.2)
for k, (yy, head, lines) in enumerate([
        (1.55, '本事例のポイント', ['異業種（和雑貨販売）の上場企業が、', 'B型事業所の承継で障害福祉へ参入',
                              '社会的責任（ESG）と既存事業の', '相乗効果を目的に挙げている']),
        (4.68, '本事例のポイント', ['異業種の上場企業が株式交換で', '就労支援事業へ新規参入',
                              '既存の指定事業所を複数取得し、', '立上げ期間を短縮'])]):
    rect(s, 6.80, yy, 4.62, 2.25, fill=PALE)
    textbox(s, 6.98, yy + 0.14, 4.3, 0.3, head, size=11, bold=True, color=NAVY)
    rich(s, 6.98, yy + 0.55, 4.3, 1.6,
         [('✓ ' + lines[0] + lines[1], dict(newpara=True, size=11, space=10, line_sp=1.2)),
          ('✓ ' + lines[2] + lines[3], dict(newpara=True, size=11, space=10, line_sp=1.2))])
textbox(s, 0.28, 7.02, 11.1, 0.30,
        '※ 出所：各社の適時開示および日本M&Aセンター・MAVISION等のM&Aニュースより当社作成。当社が関与した案件ではありません。',
        size=7.5, color=NOTE)

# ------------------------------------------------------------------ 並べ替え
new = list(prs.slides)[27:]                   # div, p1..p6
order = O[:11] + new + [O[12], O[13], O[14]] + O[15:21] + [O[11]] + O[21:]
els = {id(s): el for s, el in zip(list(prs.slides), list(LST))}
for el in list(LST):
    LST.remove(el)
for s in order:
    LST.append(els[id(s)])

print('red banners:', strip_red_banners(prs), ' broken pics:', fix_broken_pictures(prs),
      ' white headers:', force_white_headers(prs))
prs.core_properties.title = '有限会社プロス廣栄御中 ご面談資料'
prs.core_properties.author = '株式会社M&A承継機構'
prs.core_properties.last_modified_by = '株式会社M&A承継機構'
prs.save(OUT)
print(check_tables(Presentation(OUT)) or 'tables OK', '→', OUT, len(prs.slides), 'pages')

from im_paste import scrub_doc_props  # noqa: E402
scrub_doc_props(OUT, title='有限会社プロス廣栄御中 ご面談資料')
