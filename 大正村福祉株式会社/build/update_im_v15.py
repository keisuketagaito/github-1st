# -*- coding: utf-8 -*-
"""企業概要書（生活介護中部）v14 → v15：グループホーム「もみの木」のヒアリング内容を反映。

ヒアリング（2026年12月）：
  - もみの木の建物は26/6期以降に新築。碧海信用金庫から約3,700万円を借り入れて建築（7年返済）
  - 土地は代表者のご長男の所有（賃借料の支払有無は不明）、建物は会社所有
決算書との関係：26/6期末の建設仮勘定19,500千円は、もみの木の建築に係るものと推察（要確認）。
"""
import sys, copy
sys.path.insert(0, '/home/user/github-1st/.claude/skills/ma-deal-docs/scripts')
from pptx import Presentation
from pptx.util import Emu, Inches
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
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


# ===== P7 グループホーム拠点一覧 =====
s7 = S(7)
assert any(sh.has_text_frame and sh.text_frame.text == 'グループホーム拠点一覧' for sh in s7.shapes)
lead = next(sh for sh in s7.shapes if sh.name == 'object 8')
set_lines(lead.text_frame, [
    'グループホームはドリームガーデン（本体）と4拠点の計5拠点で運営。26/6期以降に「もみの木」（定員5名）を'
    '新築し、定員は20名から25名に拡大。もみの木の土地は代表者のご長男の所有。'])
gt = next(sh for sh in s7.shapes if sh.has_table)
t = gt.table
W = [1.45, 1.85, 0.6, 1.25, 1.15, 0.75, 2.32]          # 計9.37in
for col, w in zip(t._tbl.find(qn('a:tblGrid')).findall(qn('a:gridCol')), W):
    col.set('w', str(Inches(w)))
assert t.cell(5, 0).text == 'もみの木'
mom = ['もみの木', '要確認', '5名', '26/6期以降\n（新築）', '建物：自己所有\n土地：個人所有\n（代表者ご長男）', '要確認',
       '建物は碧海信用金庫から約37,000千円を借り入れて新築（7年返済）。土地の地代の支払有無・契約形態は要確認']
for c, v in enumerate(mom):
    al = PP_ALIGN.CENTER if c in (2, 3, 4, 5) else PP_ALIGN.LEFT
    PT.set_cell(t.cell(5, c), v, size=9, align=al)
t.rows[5].height = Inches(0.78)
bottom = gt.top + sum(r.height for r in t.rows)
note = next(sh for sh in s7.shapes if sh.has_text_frame and sh.text_frame.text.startswith('※定員は'))
note.top = Emu(bottom + Inches(0.12))
set_lines(note.text_frame, [
    '※定員は2026年12月のヒアリングによる（ドリームガーデン本体の定員7名は施設パンフレットでも確認）。'
    '所在地は土地保有一覧、建物の取得・供用開始は第22期の固定資産台帳による（もみの木はヒアリング）。',
    '※従前の合計20名は、ドリームガーデン7・さくら4・オリーブ5・はなみずき4の合計。'
    'もみの木の所在地・開設年月、各拠点の入居者数、短期入所の定員は要確認。'])

# ===== P9 財務ハイライト（BS）詳細 =====
tf = next(sh for sh in S(9).shapes if sh.has_text_frame and '建設仮勘定' in sh.text_frame.text).text_frame
for p_ in tf.paragraphs:
    if '建設仮勘定' in p_.text:
        set_para(p_, '　固定資産のその他に建設仮勘定19,500千円を含む（グループホーム「もみの木」の建築に係るものと推察・要確認）')
last = next(p_ for p_ in tf.paragraphs if p_.text.startswith('　（2口'))
new = copy.deepcopy(last._p); last._p.addnext(new)
from pptx.text.text import _Paragraph
set_para(_Paragraph(new, last._parent),
         '　※26/6期以降、もみの木の建築資金として約37,000千円を新規借入（7年返済・ヒアリング）')

# 詳細欄が下にはみ出さないよう、空行を詰め「内訳：」の見出し行を外す
from pptx.util import Pt
for p_ in list(tf.paragraphs):
    if p_.text == '\u3000内訳：':
        p_._p.getparent().remove(p_._p)
    elif p_.text == '':
        p_.line_spacing = Pt(6)

IB.strip_red_banners(prs)
IB.fix_broken_pictures(prs)
print('table problems (new pages only):', [x for x in PT.check_tables(prs) if x[0] in (7, 9)])
prs.save(DST)
print('saved', DST, 'slides', len(prs.slides))
