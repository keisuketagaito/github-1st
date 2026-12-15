# -*- coding: utf-8 -*-
"""企業概要書（生活介護中部）v13 → v14：グループホームの拠点・定員（ヒアリング 2026年12月）を反映。

ヒアリング：グループホームはドリームガーデン（本体）＋4拠点、合計定員25名
（ドリームガーデン7・さくら4・はなみずき4・オリーブ5・もみの木5）。従前は合計20名で、1拠点増設。
裏付け：
  - ドリームガーデン定員7名：施設パンフレット（taishomurafukushi.com/images/chirachi.pdf）
  - はなみずき：第22期 固定資産台帳「花水木 建物」事業供用 R7.10.1、地代家賃内訳「花水木 駐車場」R7.12.19〜、
    土地 岡崎市福岡町字久後13-1（R7.9.22取得）
  - さくら・オリーブ：固定資産台帳「グループホームさくら」R5.4.7・「グループホームオリーブ」R5.4.10（いずれも中古取得）、
    土地保有一覧の「ドリームさくら」「ドリームオリーブ」
  - 短期入所：WAM NET オープンデータ（つながる福祉 掲載）に ドリームガーデン（短期入所）あり
  - 従前20名＝7+4+5+4（はなみずき）→ もみの木（5名）が今回の増設と推察（要確認）
数値は財務ではないためExcelには持たない（ヒアリング事項）。
"""
import sys, copy
sys.path.insert(0, '/home/user/github-1st/.claude/skills/ma-deal-docs/scripts')
from pptx import Presentation
from pptx.util import Emu, Pt, Inches
from pptx.enum.text import PP_ALIGN
import pptx_table as PT
import im_builder as IB

SRC, DST = sys.argv[1:3]
prs = Presentation(SRC)
S = lambda n: prs.slides[n - 1]


def set_para(para, text):
    runs = para.runs
    if not runs:
        para.add_run(); runs = para.runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def set_lines(tf, lines):
    ps = tf.paragraphs
    while len(ps) < len(lines):
        ps[-1]._p.addnext(copy.deepcopy(ps[-1]._p)); ps = tf.paragraphs
    for p_, t in zip(ps, lines):
        set_para(p_, t)
    for p_ in ps[len(lines):]:
        p_._p.getparent().remove(p_._p)


def by_id(n, sid):
    return next(s for s in S(n).shapes if s.shape_id == sid)


# ===== S5 会社概要 =====
set_para(by_id(5, 4).text_frame.paragraphs[0],
         '愛知県幸田町・岡崎市でデイサービス2施設・障がい者向けグループホーム（5拠点）を運営。')
t = next(s for s in S(5).shapes if s.has_table).table
for row in t.rows:
    if row.cells[0].text == '事業内容':
        set_lines(row.cells[1].text_frame, ['デイサービス2施設・グループホーム（本体＋4拠点）'])
    if row.cells[0].text == '定員数':
        set_lines(row.cells[1].text_frame, ['合計65名', '（デイサービス20名×2施設、グループホーム25名）'])

# ===== S6 施設概要サマリー =====
set_para(by_id(6, 2).text_frame.paragraphs[0],
         'デイサービス定員数40名（20名×２施設）に対し稼働率88％、グループホームは定員20名の時点で入居率90％と'
         '高稼働を実現。グループホームは1拠点を増設し、現在は5拠点・定員25名で運営。')
set_lines(by_id(6, 38).text_frame, ['グループホーム　', 'ドリームガーデン＋4拠点'])
set_lines(by_id(6, 85).text_frame, ['985.89㎡（本体）', '282.38㎡（本体）'])
cap = [s for s in S(6).shapes if s.has_text_frame and s.text_frame.text.startswith('定員数：')]
gh = max(cap, key=lambda s: s.left)
set_lines(gh.text_frame, ['定員数：25名（5拠点）', '稼働状況：要確認'])

# ===== S8 BS 詳細：建設仮勘定 =====
for sh in S(8).shapes:
    if sh.has_text_frame:
        for p_ in sh.text_frame.paragraphs:
            if '建設仮勘定' in p_.text:
                set_para(p_, '　固定資産のその他に建設仮勘定19,500千円を含む（グループホーム新拠点の整備関連と推察・要確認）')

# ===== S11 ハイライト =====
set_lines(by_id(11, 4).text_frame, [
    '障害者向けデイサービス（定員20名）2施設、グループホーム（5拠点・定員25名）を展開。',
    by_id(11, 4).text_frame.paragraphs[1].text])

# ===== S14 ビジネスフロー =====
set_lines(by_id(14, 16).text_frame, ['ドリームガーデン', '＋4拠点'])

# ===== S34 土地保有一覧：花水木の事業名 =====
t = next(s for s in S(34).shapes if s.has_table).table
for r in range(len(t.rows)):
    if t.cell(r, 0).text.startswith('花水木'):
        for p_ in t.cell(r, 0).text_frame.paragraphs:
            if p_.text: set_para(p_, '花水木（GH）')

# ===== 新頁（S6の直後）：グループホーム拠点一覧 =====
ns = IB.duplicate_slide(prs, 33, after=5)          # 土地保有一覧（青ヘッダーの表）を雛形に
heads = [s for s in ns.shapes if s.name == 'タイトル 1']
heads.sort(key=lambda s: s.top)
set_lines(heads[0].text_frame, ['\u3000エグゼクティブ・サマリー'])
set_lines(heads[1].text_frame, ['グループホーム拠点一覧'])
lead = next(s for s in ns.shapes if s.name == 'object 8')
set_lines(lead.text_frame, [
    'グループホームはドリームガーデン（本体）と4拠点の計5拠点で運営。1拠点の増設により、'
    '定員は20名から25名に拡大。所在地の判明している4拠点は、いずれも岡崎市内（中島町・福岡町）に所在。'])
gt = next(s for s in ns.shapes if s.has_table)
gt.top = Emu(1700000)
t = gt.table
W = [1.45, 2.05, 0.6, 1.35, 0.95, 0.75, 2.22]           # 計9.37in（元の表幅）
PT.resize_cols(t, W)
PT.expand_table(t, 7, proto=2)
rows = [
    ['拠点名', '所在地', '定員', '建物の取得・\n供用開始', '土地・建物', '入居者数', '備考'],
    ['ドリームガーデン\n（本体）', '岡崎市中島町字井ノ上46-3', '7名', '2022年7月', '自己所有', '要確認',
     '完全個室・バリアフリー・エレベーター。\n短期入所の指定もあり（定員・稼働は要確認）'],
    ['さくら', '岡崎市中島町字町後24-7', '4名', '2023年4月\n（中古取得）', '自己所有', '要確認', '土地保有一覧の「ドリームさくら」'],
    ['オリーブ', '岡崎市中島町字藤屋33-5', '5名', '2023年4月\n（中古取得）', '自己所有', '要確認', '土地保有一覧の「ドリームオリーブ」'],
    ['はなみずき', '岡崎市福岡町字久後13-1', '4名', '2025年10月', '自己所有\n（駐車場は賃借）', '要確認',
     '2025年9月に土地を取得（土地保有一覧の「花水木」）'],
    ['もみの木', '要確認', '5名', '要確認', '要確認', '要確認',
     '今回増設した拠点と推察（要確認）。\n26/6期末の建設仮勘定19,500千円との関係も要確認'],
    ['合計', '', '25名', '', '', '要確認', ''],
]
for r, vals in enumerate(rows):
    for c, v in enumerate(vals):
        al = PP_ALIGN.CENTER if (r == 0 or c in (2, 3, 4, 5)) else PP_ALIGN.LEFT
        PT.set_cell(t.cell(r, c), v, size=10 if r == 0 else 9, align=al)
for r in range(1, 6):
    t.rows[r].height = Inches(0.52)
t.rows[0].height = Inches(0.5)
t.rows[6].height = Inches(0.3)
for c in range(7):
    PT.set_cell(t.cell(6, c), rows[6][c], size=9, bold=True,
                align=PP_ALIGN.CENTER if c in (2, 5) else PP_ALIGN.LEFT)

note = IB.textbox(ns, 0.28, 5.55, 9.37, 0.75,
                  '※定員は2026年12月のヒアリングによる（ドリームガーデン本体の定員7名は施設パンフレットでも確認）。'
                  '所在地は土地保有一覧、建物の取得・供用開始は第22期の固定資産台帳による。\n'
                  '※従前の合計20名＝ドリームガーデン7・さくら4・オリーブ5・はなみずき4と推察。'
                  '各拠点の指定（開設）年月、入居者数、短期入所の定員は要確認。', size=8)

IB.strip_red_banners(prs)
IB.fix_broken_pictures(prs)
print('table problems:', PT.check_tables(prs))
prs.save(DST)
print('saved', DST, 'slides', len(prs.slides))
