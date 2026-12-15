# -*- coding: utf-8 -*-
"""企業概要書（IM）ハウスフォーマットの部品ライブラリ。

当社テンプレート `assets/im_template.pptx` を複製したうえで、
本モジュールの部品だけを使ってページを組み立てる。
座標・色・フォントは実案件（鶴岡中央青果 260923／鳥塚 260924）から採取した実測値。

使い方::

    from im_builder import *
    prs = open_template()                      # テンプレートを複製して開く
    keep_slides(prs, [1,2,3,4,5,6,7,8,9, ...]) # 使う頁だけ残す（1始まり）
    s = prs.slides[4]
    clear_body(s)                              # 枠（タイトル/字幕/セクション名）を残して中身を消す
    set_title(s, '基本情報'); set_lead(s, 'リード文'); set_section(s, 'エグゼクティブサマリー')
    section_bar(s, 0.34, 1.66, 6.41, '会社概要')
    house_table(s, 0.34, 2.05, 6.41, [1.35, 5.06], rows)
    note(s, '※ 出所…')
"""
from __future__ import annotations

import copy
import os
import shutil
import tempfile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ----------------------------------------------------------------- 定数
W, H = 11.69, 8.27                     # A4横

NAVY  = RGBColor(0x0B, 0x30, 0x41)     # dk2／見出し帯・表ヘッダ
BLUE  = RGBColor(0x08, 0x89, 0xC9)     # accent4／小見出し・強調
PALE  = RGBColor(0xE1, 0xF3, 0xFB)     # accent2／淡い塗り
GREY  = RGBColor(0xE3, 0xE7, 0xE9)     # lt2／罫線・薄い塗り
BODY  = RGBColor(0x1A, 0x1A, 0x1A)     # 本文
NOTE  = RGBColor(0x5A, 0x66, 0x70)     # 注記
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GOLD  = RGBColor(0x8C, 0x6D, 0x1F)     # 比較ページの系統色A
STEEL = RGBColor(0x45, 0x68, 0x8F)     # 比較ページの系統色B
RED   = RGBColor(0xC0, 0x3A, 0x2B)     # 減額・マイナス
DARK  = RGBColor(0x20, 0x20, 0x20)

JP  = '游ゴシック'
NUM = 'Arial'

# ページ枠（テンプレートのプレースホルダ実測値）
TITLE_POS   = (0.34, 0.20, 8.53, 0.37)
LEAD_POS    = (0.50, 0.91, 10.70, 0.26)
SECTION_POS = (9.15, 0.28, 2.17, 0.20)
NOTE_POS    = (0.34, 7.25, 10.85, 0.35)

L, R = 0.34, 0.34                      # 左右マージン
CW = W - L - R                         # コンテンツ幅 11.01
BODY_TOP = 1.51                        # 本文開始Y（字幕の下）
BODY_BOTTOM = 7.20                     # 本文下限（注記の上）

COL_L_W = 6.61                         # 2カラム時の左幅
COL_R_X = 7.06                         # 2カラム時の右X
COL_R_W = 4.29                         # 2カラム時の右幅

TABLE_STYLE_ID = '{5940675A-B579-460E-94D1-54222C63F5DA}'

_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         '..', 'assets', 'im_template.pptx')


# ----------------------------------------------------------------- 基盤
def open_template(path: str | None = None) -> Presentation:
    """テンプレートを一時ファイルへ複製して開く（原本は書き換えない）。"""
    src = path or os.path.normpath(_TEMPLATE)
    tmp = tempfile.NamedTemporaryFile(suffix='.pptx', delete=False)
    tmp.close()
    shutil.copyfile(src, tmp.name)
    prs = Presentation(tmp.name)
    force_white_headers(prs)        # 見出し帯・中扉の白文字を明示の白に（依頼者のPowerPointで黒く出るため）
    return prs


def _sldIdLst(prs):
    return prs.slides._sldIdLst


def delete_slide(prs, index: int) -> None:
    """0始まりのindexのスライドを削除する。"""
    lst = _sldIdLst(prs)
    ids = list(lst)
    rid = ids[index].get(qn('r:id'))
    prs.part.drop_rel(rid)
    lst.remove(ids[index])


def keep_slides(prs, keep_1based: list[int]) -> None:
    """指定した頁番号（1始まり）だけ残して他を削除する。"""
    keep = {i - 1 for i in keep_1based}
    for i in sorted(set(range(len(prs.slides._sldIdLst))) - keep, reverse=True):
        delete_slide(prs, i)


def _unique_slide_partname(prs):
    """既存パート名と衝突しないスライドのパート名を返す。

    スライドを削除してから add_slide() すると python-pptx が既存と同じ
    partname を振ることがあり、保存時に zip 内で重複して壊れる。
    """
    from pptx.opc.packuri import PackURI
    used = {p.partname for p in prs.part.package.iter_parts()}
    i = 1
    while True:
        cand = PackURI('/ppt/slides/slide%d.xml' % i)
        if cand not in used:
            return cand
        i += 1


_R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def _relink(src_part, dst_part, element):
    """複製した図形XMLが参照する rId を、複製先のリレーションに張り替える。

    これをしないと画像を含むスライドを複製した瞬間にファイルが壊れる
    （<blip r:embed> が存在しないrIdを指す）。
    """
    attrs = ('{%s}embed' % _R_NS, '{%s}id' % _R_NS, '{%s}link' % _R_NS)
    mapping = {}
    for el in element.iter():
        for a in attrs:
            rid = el.get(a)
            if not rid:
                continue
            if rid not in mapping:
                try:
                    rel = src_part.rels[rid]
                except KeyError:
                    continue
                if rel.is_external:
                    mapping[rid] = dst_part.rels.get_or_add_ext_rel(
                        rel.reltype, rel.target_ref)
                else:
                    mapping[rid] = dst_part.relate_to(rel.target_part, rel.reltype)
            if rid in mapping:
                el.set(a, mapping[rid])


def duplicate_slide(prs, index: int, after: int | None = None):
    """index（0始まり）のスライドを複製し、after の直後へ挿入する。"""
    src = prs.slides[index]
    dst = prs.slides.add_slide(src.slide_layout)
    dst.part.partname = _unique_slide_partname(prs)
    for sh in list(dst.shapes):
        sh._element.getparent().remove(sh._element)
    for sh in src.shapes:
        el = copy.deepcopy(sh._element)
        _relink(src.part, dst.part, el)
        dst.shapes._spTree.append(el)
    lst = _sldIdLst(prs)
    ids = list(lst)
    new = ids[-1]
    lst.remove(new)
    pos = (after if after is not None else index) + 1
    lst.insert(pos, new)
    return prs.slides[pos]


def strip_red_banners(prs) -> int:
    """テンプレート由来の赤帯（社内向け指示）を全スライドから削除する。"""
    n = 0
    for s in prs.slides:
        for sh in list(s.shapes):
            if not sh.has_text_frame:
                continue
            red = False
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    try:
                        if run.font.color and run.font.color.rgb == RGBColor(0xFF, 0x00, 0x00):
                            red = True
                    except Exception:
                        pass
            if red:
                sh._element.getparent().remove(sh._element)
                n += 1
    return n


def force_white_headers(prs) -> int:
    """見出し帯・中扉の白文字を「明示の白（FFFFFF）」にする。戻り値は直した箇所の数。

    テンプレートの白文字は、①タイトルのプレースホルダーがレイアウトの lstStyle（schemeClr bg1）から
    継承する、②右上の章名などが schemeClr bg1 を指定する、の2通りで決まっている。LibreOffice では白く出るが、
    依頼者の PowerPoint では黒文字で表示され、毎回手で白に直していた（2026/11）。継承やテーマ色に頼らず、
    文字の書式に srgbClr FFFFFF を直接書く。open_template/open_vr_template と保存前に呼ぶ。
    """
    from pptx.oxml.ns import qn as _q
    from lxml import etree as _et
    A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    n = 0

    def _white(fill):
        nonlocal n
        for ch in list(fill):
            fill.remove(ch)
        _et.SubElement(fill, f'{{{A}}}srgbClr', val='FFFFFF')
        n += 1

    def _layout_white(sh, layout):
        try:
            idx, typ = sh.placeholder_format.idx, sh.placeholder_format.type
        except Exception:
            return False
        for lp in layout.placeholders:
            if lp.placeholder_format.idx == idx or lp.placeholder_format.type == typ:
                d = lp._element.find('.//' + _q('a:lstStyle') + '/' + _q('a:lvl1pPr') + '/' + _q('a:defRPr'))
                if d is not None:
                    c = d.find(_q('a:solidFill') + '/' + _q('a:schemeClr'))
                    return c is not None and c.get('val') in ('bg1', 'lt1')
                return False
        return False

    for slide in prs.slides:
        root = slide._element
        # ① schemeClr bg1/lt1 で白を指定している文字 → 明示の白
        for tag in ('a:rPr', 'a:defRPr', 'a:endParaRPr'):
            for rp in root.iter(_q(tag)):
                f = rp.find(_q('a:solidFill'))
                if f is not None and f.find(_q('a:schemeClr')) is not None and f.find(_q('a:schemeClr')).get('val') in ('bg1', 'lt1'):
                    _white(f)
        # ①' 図形のスタイル（p:style/a:fontRef＝lt1/bg1）で白文字になっている図形 → 各ランに明示の白
        for sp in root.iter(_q('p:sp')):
            fr = sp.find(_q('p:style') + '/' + _q('a:fontRef'))
            c = fr.find(_q('a:schemeClr')) if fr is not None else None
            if c is None or c.get('val') not in ('lt1', 'bg1'):
                continue
            # 図形自身の段落書式（lstStyle の lvl1）で文字色を決めているものは、その色が優先されるので触らない。
            # 例：「本件のご照会先」「本件に関する問い合わせ先」はスタイルが lt1 でも lvl1 が tx1（黒）。
            # ここを白にすると白地に白文字で見出しが消える（2026/12 LogiTechnoService で発覚）
            own = sp.find(_q('p:txBody') + '/' + _q('a:lstStyle') + '/' + _q('a:lvl1pPr') + '/' + _q('a:defRPr')
                          + '/' + _q('a:solidFill'))
            if own is not None and len(own) and own[0].get('val') not in ('FFFFFF', 'lt1', 'bg1'):
                continue
            for r in sp.iter(_q('a:r')):
                rp = r.find(_q('a:rPr'))
                if rp is None:
                    rp = _et.Element(_q('a:rPr')); r.insert(0, rp)
                if rp.find(_q('a:solidFill')) is not None or rp.find(_q('a:gradFill')) is not None:
                    continue
                f = _et.Element(f'{{{A}}}solidFill')
                ln = rp.find(_q('a:ln'))
                (ln.addnext(f) if ln is not None else rp.insert(0, f))
                _white(f)
        # ② レイアウトから白を継承しているタイトル等 → 各ランに明示の白
        for sh in slide.placeholders:
            if not sh.has_text_frame or not _layout_white(sh, slide.slide_layout):
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    rp = r._r.get_or_add_rPr()
                    f = rp.find(_q('a:solidFill'))
                    if f is None:
                        f = _et.Element(f'{{{A}}}solidFill')
                        ln = rp.find(_q('a:ln'))
                        if ln is not None:
                            ln.addnext(f)
                        else:
                            rp.insert(0, f)
                    elif f.find(_q('a:srgbClr')) is not None and f.find(_q('a:srgbClr')).get('val') == 'FFFFFF':
                        continue
                    _white(f)
    return n


def fix_broken_pictures(prs) -> int:
    """解決できない画像参照を持つ図形を削除する。

    テンプレートの中扉（Section扉）には、リレーションが欠落した0×0の
    図形が2つ残っており、そのまま保存すると PowerPoint が
    「修復が必要」と判定する。テンプレート由来の既知の不具合なので、
    ビルドの最初に必ず通すこと。
    """
    n = 0
    for s in prs.slides:
        for sh in list(s.shapes):
            el = sh._element
            bad = False
            for e in el.iter():
                rid = e.get('{%s}embed' % _R_NS) or e.get('{%s}link' % _R_NS)
                if rid and rid not in s.part.rels:
                    bad = True
                    break
            if bad:
                el.getparent().remove(el)
                n += 1
    return n


FRAME_KEEP = ('タイトル', '字幕')


def clear_body(slide, keep_names=()) -> None:
    """タイトル／字幕／セクション名を残し、本文領域の図形を全て削除する。"""
    for sh in list(slide.shapes):
        if sh.is_placeholder and sh.placeholder_format.idx in (0, 1):
            continue
        if sh.name in keep_names:
            continue
        try:
            if sh.name.startswith('タイトル') and abs(sh.left / 914400 - SECTION_POS[0]) < 0.4:
                continue          # 右上のセクション名テキストボックス
        except Exception:
            pass
        sh._element.getparent().remove(sh._element)


# ----------------------------------------------------------------- 文字
def _apply_font(run, size, bold, color, font):
    f = run.font
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = color
    if font:
        f.name = font
        rPr = run._r.get_or_add_rPr()
        for tag in ('a:latin', 'a:ea', 'a:cs'):
            el = rPr.find(qn(tag))
            if el is None:
                el = rPr.makeelement(qn(tag), {})
                rPr.append(el)
            el.set('typeface', font)


def no_bullet(paragraph):
    """テンプレート由来の箇条書き記号を消す。"""
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ('a:buChar', 'a:buAutoNum', 'a:buBlip'):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    if pPr.find(qn('a:buNone')) is None:
        pPr.append(pPr.makeelement(qn('a:buNone'), {}))


def set_text(shape, text, size=None, bold=None, color=None, font=JP,
             align=None, line_sp=None, space=None, bullet=None):
    """図形のテキストを差し替える（最初の段落の書式を踏襲）。"""
    tf = shape.text_frame
    for p in list(tf.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    lines = str(text).split('\n')
    p0 = tf.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    for i, ln in enumerate(lines):
        p = p0 if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        if line_sp:
            p.line_spacing = line_sp
        if space is not None:
            p.space_after = Pt(space)
        if bullet is False:
            no_bullet(p)
        run = p.add_run()
        run.text = ln
        _apply_font(run, size, bold, color, font)
    return shape


def _ph(slide, idx):
    for sh in slide.shapes:
        if sh.is_placeholder and sh.placeholder_format.idx == idx:
            return sh
    return None


def set_title(slide, text):
    sh = _ph(slide, 0)
    if sh is not None:
        set_text(sh, text, font=JP)
    return sh


def set_cover_title(slide, industry: str, area: str):
    """表紙タイトル。「企業概要書」は既定サイズ、「<業種／地区>」は24ptで続ける。

    当社の表紙はこの2ラン構成が決まり。1ランで書くと折り返して
    下の罫線と重なる（鶴岡260923・鳥塚260924いずれもこの構成）。
    """
    sh = _ph(slide, 0)
    if sh is None:
        return None
    tf = sh.text_frame
    for p in list(tf.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    p0 = tf.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    r1 = p0.add_run()
    r1.text = '企業概要書  '
    r2 = p0.add_run()
    r2.text = f'<{industry}／{area}>'
    r2.font.size = Pt(24)
    return sh


def set_lead(slide, text):
    """字幕（リード文）。『だから何なのか』を1〜2行で断言する。全角110字目安。"""
    sh = _ph(slide, 1)
    if sh is not None:
        set_text(sh, text, font=JP)
    return sh


def set_section(slide, text):
    for sh in slide.shapes:
        if (not sh.is_placeholder and sh.has_text_frame
                and abs(sh.left / 914400 - SECTION_POS[0]) < 0.4
                and sh.top / 914400 < 0.5):
            set_text(sh, text, size=12, bold=True, font=JP)
            return sh
    return textbox(slide, *SECTION_POS, text, size=12, bold=True,
                   align=PP_ALIGN.RIGHT, font=JP)


def textbox(slide, x, y, w, h, text='', size=10, bold=False, color=BODY,
            font=JP, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
            line_sp=None, space=0):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    for i, ln in enumerate(str(text).split('\n')):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space)
        if line_sp:
            p.line_spacing = line_sp
        run = p.add_run()
        run.text = ln
        _apply_font(run, size, bold, color, font)
    return box


def rich(slide, x, y, w, h, parts, anchor=MSO_ANCHOR.TOP):
    """見出し＋本文が交互に続くブロック。parts=[(text, style_dict), ...]

    style_dict: newpara/size/bold/color/font/align/line_sp/space
    """
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    first = True
    for text, st in parts:
        if st.get('newpara') and not first:
            p = tf.add_paragraph()
        p.space_after = Pt(st.get('space', 2))
        if st.get('line_sp'):
            p.line_spacing = st['line_sp']
        p.alignment = st.get('align', PP_ALIGN.LEFT)
        if text != '':
            run = p.add_run()
            run.text = text
            _apply_font(run, st.get('size', 9), st.get('bold', False),
                        st.get('color', BODY), st.get('font', JP))
        first = False
    return box


def note(slide, text, y=None, size=7.5):
    """最下部の注記（※で始まる出所・補足・要確認事項）。"""
    x, y0, w, h = NOTE_POS
    return textbox(slide, x, y if y is not None else y0, w, h, text,
                   size=size, color=NOTE, font=JP, line_sp=1.12, space=1)


# ----------------------------------------------------------------- 図形
def _noshadow(sp):
    try:
        sp.shadow.inherit = False
    except Exception:
        pass


def rect(slide, x, y, w, h, fill=None, line=None, lw=0.75,
         shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    _noshadow(sp)
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(lw)
    sp.text_frame.word_wrap = True
    return sp


def section_bar(slide, x, y, w, text, h=0.39, size=14):
    """本文内の区画見出し（紺帯）。会社概要／株主／役員 などに使う。"""
    sp = rect(slide, x, y, w, h, fill=NAVY)
    set_text(sp, text, size=size, bold=True, color=WHITE, font=JP,
             align=PP_ALIGN.LEFT)
    sp.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    sp.text_frame.margin_left = Inches(0.12)
    return y + h


def comment_box(slide, x, y, w, h, parts, title='Comment', title_size=16):
    """右カラムの Comment ボックス（枠＋見出し＋本文）。

    parts は rich() と同じ形式。見出しは ≪…≫ を BLUE 太字で。
    """
    frame = rect(slide, x, y, w, h, fill=WHITE, line=NAVY, lw=1.0)
    textbox(slide, x + 0.10, y + 0.08, w - 0.20, 0.30, title,
            size=title_size, bold=True, color=NAVY, font=JP)
    rich(slide, x + 0.12, y + 0.46, w - 0.24, h - 0.56, parts)
    return frame


def kv_boxes(slide, x, y, w, items, box_h=0.98, gap=0.06,
             head='本件のポイント', head_h=0.39):
    """『本件のポイント』の縦積みカード（見出し紺帯＋白カード×n）。

    items=[(見出し, 本文), ...]
    """
    if head:
        hb = rect(slide, x, y, w, head_h, fill=NAVY)
        set_text(hb, head, size=11, bold=True, color=WHITE, font=JP)
        hb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        hb.text_frame.margin_left = Inches(0.12)
        y += head_h + gap
    for ttl, txt in items:
        card = rect(slide, x, y, w, box_h, fill=WHITE, line=GREY, lw=0.75)
        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.10)
        tf.margin_top = tf.margin_bottom = Inches(0.05)
        p0 = tf.paragraphs[0]
        r = p0.add_run()
        r.text = ttl
        _apply_font(r, 10, True, BLUE, JP)
        p1 = tf.add_paragraph()
        p1.line_spacing = 1.14
        r2 = p1.add_run()
        r2.text = txt
        _apply_font(r2, 9, False, BODY, JP)
        y += box_h + gap
    return y


def feature_bands(slide, items, x=0.49, y=1.23, w=10.71, h=1.81, gap=0.38):
    """『特徴／強み／成長性』の3バンド（鳥塚フォーマット）。

    items=[(ラベル, 見出し, 本文), ...]
    """
    for label, head, txt in items:
        rect(slide, x, y, w, h, fill=WHITE, line=GREY, lw=0.75)
        rect(slide, x, y, 0.055, h, fill=NAVY)
        lb = rect(slide, x + 0.22, y + 0.38, 1.30, 1.06, fill=NAVY)
        set_text(lb, label, size=13, bold=True, color=WHITE, font=JP,
                 align=PP_ALIGN.CENTER)
        lb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        textbox(slide, x + 1.82, y + 0.28, w - 2.05, 0.34, head,
                size=14, bold=True, color=NAVY, font=JP)
        textbox(slide, x + 1.82, y + 0.72, w - 2.05, h - 0.90, txt,
                size=10.5, bold=False, color=BODY, font=JP, line_sp=1.22)
        y += h + gap
    return y


def point_band(slide, x, y, w, items, h=0.92, label='ポイント'):
    """最下部の『ポイント』帯（✓×n）。鳥塚フォーマット。"""
    rect(slide, x, y, w, h, fill=PALE, line=GREY, lw=0.75,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(slide, x, y, 1.55, h, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    textbox(slide, x + 0.10, y + h / 2 - 0.12, 1.39, 0.24, label,
            size=13, bold=True, color=WHITE, font=JP, align=PP_ALIGN.CENTER)
    n = len(items)
    colw = (w - 1.72) / n
    for i, t in enumerate(items):
        cx = x + 1.72 + i * colw
        ov = rect(slide, cx, y + h / 2 - 0.13, 0.26, 0.26, fill=BLUE,
                  shape=MSO_SHAPE.OVAL)
        set_text(ov, '✓', size=12, bold=True, color=WHITE, font=JP,
                 align=PP_ALIGN.CENTER)
        ov.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        textbox(slide, cx + 0.34, y + 0.18, colw - 0.44, h - 0.30, t,
                size=9.3, bold=True, color=DARK, font=JP, line_sp=1.18,
                anchor=MSO_ANCHOR.MIDDLE)
    return y + h


# ----------------------------------------------------------------- 表
def _set_cell(cell, text, size, bold, color, font, align, fill):
    cell.margin_left = Inches(0.05)
    cell.margin_right = Inches(0.05)
    cell.margin_top = Inches(0.01)
    cell.margin_bottom = Inches(0.01)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    tf = cell.text_frame
    tf.word_wrap = True
    for p in list(tf.paragraphs[1:]):
        p._p.getparent().remove(p._p)
    txt = '　' if text in (None, '') else str(text)
    lines = txt.split('\n')
    p0 = tf.paragraphs[0]
    for r in list(p0.runs):
        r._r.getparent().remove(r._r)
    for i, ln in enumerate(lines):
        p = p0 if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = ln
        _apply_font(run, size, bold, color, font)


def is_number(s) -> bool:
    s = str(s)
    return bool(s) and all(ch in '0123456789,.△▲%-−+ ()' for ch in s)


def house_table(slide, x, y, w, col_w, rows, row_h=0.23, head_h=0.23,
                size=8.5, head_rows=1, bold_rows=(), aligns=None,
                head_fill=NAVY, fills=None, red_minus=True):
    """当社標準の表。

    - ヘッダ：紺地・白文字・8.5pt太字・中央揃え
    - 本文　：白地・1A1A1A・8.5pt、文字は游ゴシック左寄せ／数字はArial右寄せ
    - col_w は相対幅でよい（w に合わせて正規化する）

    rows[0] の先頭セルには「（単位：千円）」を置くのが当社の慣行。
    """
    nr, nc = len(rows), len(col_w)
    scale = w / sum(col_w)
    gf = slide.shapes.add_table(
        nr, nc, Inches(x), Inches(y), Inches(w),
        Inches(head_h * head_rows + row_h * (nr - head_rows)))
    t = gf.table
    tbl = t._tbl
    pr = tbl.find(qn('a:tblPr'))
    if pr is not None:
        pr.set('firstRow', '0')
        pr.set('bandRow', '0')
        st = pr.find(qn('a:tableStyleId'))
        if st is None:
            st = pr.makeelement(qn('a:tableStyleId'), {})
            pr.append(st)
        st.text = TABLE_STYLE_ID
    for j, cw in enumerate(col_w):
        t.columns[j].width = Emu(int(Inches(cw * scale)))
    for i in range(nr):
        t.rows[i].height = Inches(head_h if i < head_rows else row_h)
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            txt = '' if val is None else str(val)
            if i < head_rows:
                _set_cell(t.cell(i, j), txt, size, True, WHITE,
                          JP if j == 0 else NUM, PP_ALIGN.CENTER, head_fill)
                continue
            num = is_number(txt)
            if aligns and j < len(aligns):
                al = aligns[j]
            else:
                al = PP_ALIGN.LEFT if j == 0 else (
                    PP_ALIGN.RIGHT if num else PP_ALIGN.LEFT)
            col = RED if (red_minus and txt.startswith(('△', '▲'))) else BODY
            bg = WHITE
            if fills:
                bg = fills.get((i, j), fills.get(('row', i), WHITE))
            _set_cell(t.cell(i, j), txt, size, i in bold_rows, col,
                      NUM if num else JP, al, bg)
    for i in range(nr):
        for j in range(nc):
            tcPr = t.cell(i, j)._tc.get_or_add_tcPr()
            for tag in ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'):
                el = tcPr.makeelement(qn(tag), {'w': '6350', 'cap': 'flat',
                                                'cmpd': 'sng', 'algn': 'ctr'})
                sf = el.makeelement(qn('a:solidFill'), {})
                sf.append(sf.makeelement(qn('a:srgbClr'), {'val': 'B9C2C7'}))
                el.append(sf)
                tcPr.append(el)
    return gf


# ----------------------------------------------------------------- 図表
def bar_chart(slide, x, y, w, h, labels, values, title=None,
              highlight=None, unit='', value_fmt='{:,}', size=8):
    """簡易縦棒グラフ（図形で描画。後から数字を直せるように画像にしない）。"""
    rect(slide, x, y, w, h, fill=RGBColor(0xFB, 0xFC, 0xFD), line=GREY, lw=0.75)
    if title:
        textbox(slide, x + 0.12, y + 0.08, w - 0.24, 0.22, title,
                size=9, bold=True, color=NAVY, font=JP)
    n = len(values)
    mx = max(values) if values else 1
    base = y + h - 0.34
    maxh = h - (0.62 if title else 0.42) - 0.20
    colw = (w - 0.56) / n
    for i, (v, lb) in enumerate(zip(values, labels)):
        bh = maxh * (v / mx) if mx else 0
        bx = x + 0.34 + i * colw
        rect(slide, bx, base - bh, colw * 0.60, bh,
             fill=NAVY if (highlight is not None and i == highlight) else BLUE)
        textbox(slide, bx - 0.08, base - bh - 0.20, colw * 0.76, 0.18,
                value_fmt.format(v), size=size - 1.2, color=NAVY,
                align=PP_ALIGN.CENTER, font=NUM)
        textbox(slide, bx - 0.08, base + 0.05, colw * 0.76, 0.18, lb,
                size=size - 1, color=NOTE, align=PP_ALIGN.CENTER, font=NUM)
    rect(slide, x + 0.24, base, w - 0.44, 0.015, fill=GREY)
    if unit:
        textbox(slide, x, y - 0.20, w, 0.18, unit, size=7.5, color=NOTE,
                align=PP_ALIGN.RIGHT, font=JP)


def flow_block(slide, x, y, w, h, title, lines, color=BLUE,
               fill=RGBColor(0xF7, 0xFA, 0xFC)):
    """商流図のブロック（左に色帯＋見出し＋明細）。"""
    rect(slide, x, y, w, h, fill=fill, line=color, lw=1.0)
    rect(slide, x, y, 0.055, h, fill=color)
    textbox(slide, x + 0.16, y + 0.10, w - 0.30, 0.24, title,
            size=9.5, bold=True, color=NAVY, font=JP)
    textbox(slide, x + 0.16, y + 0.40, w - 0.30, h - 0.50, lines,
            size=8.3, color=NOTE, font=JP, line_sp=1.18, space=1)


def photo_tile(slide, path, x, y, w, h, caption=None, cap_size=8,
               line=GREY, lw=0.75):
    """写真を枠いっぱいに中央トリミングして置く。無ければ何もせず None を返す。

    概要書の写真は「枠を決めてから中身を入れる」。縦横比の違う写真を
    そのまま並べると天地が揃わず、素人がつくった資料に見える。
    `crop_*` はPowerPoint側のトリミングなので原本は劣化しない。

    **ファイルが無いときは何も描かない**のが肝心。写真の受領待ちでも
    頁として成立する作りにしておけば、届いた順に差し込むだけで完成する。

        photo_tile(s, f'{PH}/外観01.jpg', 0.34, 1.62, 3.44, 2.30, '店舗外観')
    """
    if not path or not os.path.exists(path):
        return None
    pic = slide.shapes.add_picture(path, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    try:
        iw, ih = pic.image.size
        box, src = w / h, iw / ih
        if src > box:                      # 原本が横長 → 左右を切る
            f = (1 - box / src) / 2
            pic.crop_left = pic.crop_right = f
        elif src < box:                    # 原本が縦長 → 上下を切る
            f = (1 - src / box) / 2
            pic.crop_top = pic.crop_bottom = f
    except Exception:
        pass
    if line is not None:
        pic.line.color.rgb = line
        pic.line.width = Pt(lw)
    if caption:
        textbox(slide, x, y + h + 0.04, w, 0.20, caption,
                size=cap_size, color=NOTE, font=JP)
    return pic


def photo_slot(slide, path, x, y, w, h, caption=None, label='写真',
               cap_size=8):
    """写真の差込み枠。ファイルがあれば写真を、無ければ枠と見出しを描く。

    `photo_tile()` は無ければ何も描かないが、こちらは**撮影・受領の予定がある枠**を
    資料上に明示したいときに使う（売主に撮影を依頼している、等）。
    枠が残ったまま買手に出すことはできないため、納品前に必ず埋めること。
    `check_photo_slots()` で未充足の枠を検出できる。
    """
    if path and os.path.exists(path):
        return photo_tile(slide, path, x, y, w, h, caption, cap_size)
    box = rect(slide, x, y, w, h, fill=PALE, line=BLUE, lw=1.0)
    box.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    textbox(slide, x, y + h / 2 - 0.22, w, 0.26, label, size=12, bold=True,
            color=BLUE, font=JP, align=PP_ALIGN.CENTER)
    textbox(slide, x, y + h / 2 + 0.06, w, 0.22, '（受領後に差込み）', size=8.5,
            color=NOTE, font=JP, align=PP_ALIGN.CENTER)
    if caption:
        textbox(slide, x, y + h + 0.04, w, 0.20, caption,
                size=cap_size, color=NOTE, font=JP)
    return None


def check_photo_slots(prs) -> list:
    """未充足の写真枠（「（受領後に差込み）」の文字）が残る頁を返す。納品前に通す。"""
    out = []
    for i, slide in enumerate(prs.slides, 1):
        def walk(shapes):
            for sh in shapes:
                if sh.shape_type == 6:
                    walk(sh.shapes)
                    continue
                if sh.has_text_frame and '受領後に差込み' in sh.text_frame.text:
                    out.append(i)
        walk(slide.shapes)
    return sorted(set(out))


def photo_strip(slide, items, x, y, w, h, gap=0.14, cap_size=8):
    """写真を横一列に並べる。存在するファイルだけを詰めて配置する。

    items=[(パス, キャプション), ...]。戻り値は実際に置けた枚数。
    0枚なら何も描かないので、呼び出し側は戻り値を見て
    「写真が無い前提のレイアウト」に切り替えられる。
    """
    have = [(p, c) for p, c in items if p and os.path.exists(p)]
    if not have:
        return 0
    n = len(have)
    tw = (w - gap * (n - 1)) / n
    for i, (p, c) in enumerate(have):
        photo_tile(slide, p, x + i * (tw + gap), y, tw, h, c, cap_size)
    return n


def connector(slide, x, y, w, color=BLUE, thickness=0.024):
    rect(slide, x, y - thickness / 2, w, thickness, fill=color)


# ----------------------------------------------------------------- 書式
# ----------------------------------------------------------------- LP型頁（画像中心で「優良企業」として見せる頁）
# 使い方と頁の型は references/im-lp-pages.md。実例は examples/logitechno_261215/（依頼者評価「凄く良い」2026/12）。
SOFT  = RGBColor(0xF7, 0xF9, 0xFB)     # KPIタイル・交互行の地
ICE   = RGBColor(0xEE, 0xF5, 0xFB)     # 画面・説明図の背景
ACC_L = RGBColor(0xBF, 0xE6, 0xF7)     # 紺地の上の淡い水色（キャッチの上の一言・✓）
BAR_L = RGBColor(0x9D, 0xC3, 0xE6)     # 棒グラフの過去期


def lp_frame(slide, title, section):
    """複製した頁を白紙に戻し、タイトルと右上の章名だけを残す（LP型頁の土台）。

    テンプレートの「サービス概要・製品一例」（テンプレ11）などを duplicate_slide で複製してから呼ぶ。
    """
    import im_paste as _ip
    sec = None
    for sh in list(slide.shapes):
        if sh.is_placeholder and sh.placeholder_format.idx == 0:
            continue
        if (not sh.is_placeholder and sh.has_text_frame and sh.top is not None and sh.top / 914400 < 0.5
                and sh.left / 914400 > SECTION_POS[0] - 0.6):
            sec = sh
            continue
        sh._element.getparent().remove(sh._element)
    set_title(slide, title)
    if sec is not None:
        _ip.set_text(sec, section)          # 章名は書式（白・太字）を保って差し替える
    else:
        set_section(slide, section)
    return slide


def lp_head(slide, catch, lead, lead_size=10.5, y=0.98):
    """LP型頁の見出し：キャッチ（18pt紺太字・1行）＋説明（1〜2行）。テンプレの字幕枠は使わない。"""
    textbox(slide, L, y, CW, 0.40, catch, size=18, bold=True, color=NAVY)
    return textbox(slide, L, y + 0.42, CW, 0.42, lead, size=lead_size, color=BODY, line_sp=1.1)


def fit_pic(slide, path, x, y, w, h, bg=None, pad=0.06):
    """説明図・システム画面・地図は**切らずに**枠内へ収める（photo_tile は中央トリミングなので図の文字が切れる）。

    bg を渡すと枠を淡色で塗ってから pad だけ内側に置く。ファイルが無ければ何も描かず None。
    """
    if not path or not os.path.exists(path):
        return None
    if bg is not None:
        rect(slide, x, y, w, h, fill=bg)
        x, y, w, h = x + pad, y + pad, w - pad * 2, h - pad * 2
    from PIL import Image as _Im
    iw, ih = _Im.open(path).size
    r = min(w / iw, h / ih)
    pw, ph = iw * r, ih * r
    return slide.shapes.add_picture(path, Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def hero_band(slide, photo, kicker, lines, sub, x=L, y=0.98, w=CW, h=2.58, photo_w=4.90):
    """LP型頁の冒頭の帯：左＝紺地にキャッチ（30pt白・1〜2行）、右＝写真（中央トリミング）、下に青の細線。"""
    rect(slide, x, y, w, h, fill=NAVY)
    photo_tile(slide, photo, x + w - photo_w, y, photo_w, h, line=None)
    rect(slide, x, y + h, w, 0.06, fill=BLUE)
    tw = w - photo_w - 0.55
    textbox(slide, x + 0.36, y + 0.18, tw, 0.30, kicker, size=12.5, bold=True, color=ACC_L)
    for i, ln in enumerate(lines):
        textbox(slide, x + 0.36, y + 0.52 + i * 0.60, tw, 0.62, ln, size=30, bold=True, color=WHITE)
    textbox(slide, x + 0.36, y + 1.88, tw, 0.55, sub, size=10, color=ACC_L, line_sp=1.15)


def kpi_tile(slide, x, y, w, h, big, unit, label, big_size=30):
    """数字で語るタイル：大きな数字（Arial紺太字）＋単位＋下にラベル。上辺に青の細線。"""
    rect(slide, x, y, w, h, fill=SOFT, line=GREY)
    rect(slide, x, y, w, 0.06, fill=BLUE)
    textbox(slide, x + 0.10, y + 0.12, w / 2 + 0.05, 0.55, big, size=big_size, bold=True, color=NAVY,
            align=PP_ALIGN.RIGHT, font=NUM)
    textbox(slide, x + w / 2 + 0.20, y + 0.36, w / 2 - 0.25, 0.30, unit, size=12, bold=True, color=NAVY)
    textbox(slide, x + 0.05, y + h - 0.32, w - 0.10, 0.24, label, size=8.5, color=NOTE, align=PP_ALIGN.CENTER)


def kpi_row(slide, y, items, x=L, w=CW, h=1.05, gap=0.15, big_size=32):
    """kpi_tile を横に並べる。items: [(数字, 単位, ラベル), …]（3〜4個）。数字はマスターから読む。"""
    kw = (w - gap * (len(items) - 1)) / len(items)
    for i, (big, unit, lab) in enumerate(items):
        kpi_tile(slide, x + i * (kw + gap), y, kw, h, big, unit, lab, big_size=big_size)


def badge(slide, x, y, d, text, fill=BLUE, size=12):
    """丸い番号バッジ（01・02…、研究会の回数など）。"""
    rect(slide, x, y, d, d, fill=fill, line=WHITE, lw=1.5, shape=MSO_SHAPE.OVAL)
    textbox(slide, x, y + d / 2 - 0.15, d, 0.30, text, size=size, bold=True, color=WHITE,
            align=PP_ALIGN.CENTER, font=NUM)


def lp_bar(slide, x, y, w, text, sub=None, h=0.40, size=13):
    """パネルの見出し帯（紺地・白文字）。sub は右寄せの補足（淡い水色）。"""
    rect(slide, x, y, w, h, fill=NAVY)
    textbox(slide, x + 0.15, y + 0.04, w * 0.6, h - 0.08, text, size=size, bold=True, color=WHITE,
            anchor=MSO_ANCHOR.MIDDLE)
    if sub:
        textbox(slide, x + w * 0.35, y + 0.10, w * 0.65 - 0.12, h - 0.16, sub, size=9, color=ACC_L,
                align=PP_ALIGN.RIGHT)


def timeline(slide, x, y, w, items, title=None, planned_last=False):
    """沿革の年表（横一列）。items: [(年月, ラベル), …]。ラベルは改行で2行まで。

    planned_last=True で最後の点を白抜きにし「（予定）」を付ける。y はタイトルの上端（title なしでも同じ基準）。
    """
    if title:
        textbox(slide, x, y, w, 0.28, title, size=11, bold=True, color=NAVY)
    step = w / len(items)
    rect(slide, x + step / 2, y + 0.66, step * (len(items) - 1), 0.03, fill=PALE)
    for i, (d, lab) in enumerate(items):
        cx = x + step * (i + 0.5)
        last = planned_last and i == len(items) - 1
        textbox(slide, cx - 0.45, y + 0.32, 0.9, 0.22, d, size=9, bold=True, color=NAVY,
                align=PP_ALIGN.CENTER, font=NUM)
        rect(slide, cx - 0.11, y + 0.56, 0.22, 0.22, fill=WHITE if last else BLUE, line=BLUE, lw=1.5,
             shape=MSO_SHAPE.OVAL)
        textbox(slide, cx - 0.48, y + 0.86, 0.96, 0.45, lab + ('（予定）' if last else ''), size=8,
                color=BODY, align=PP_ALIGN.CENTER, line_sp=1.05)


def mini_bars(slide, x, y, w, labels, values, title=None, sub_values=None, sub_label='EBITDA*',
              fmt=lambda v: f'{v / 1e6:,.1f}', h=0.78, bw=0.62):
    """業績の推移を図形の棒で示す（直近期は紺、過去期は淡青）。sub_values は棒の右に小さく添える（調整後EBITDA等）。

    値はマスターから読んだ円単位を渡し、fmt で百万円表示にする。y はタイトルの上端。
    """
    if title:
        textbox(slide, x, y, w, 0.28, title, size=11, bold=True, color=NAVY)
    base, step = y + 1.36, w / len(values)
    top = max(values) or 1
    for i, (lab, val) in enumerate(zip(labels, values)):
        bx = x + 0.15 + i * step
        bh = h * max(val, 0) / top
        rect(slide, bx, base - bh, bw, bh, fill=NAVY if i == len(values) - 1 else BAR_L)
        textbox(slide, bx - 0.3, base - bh - 0.24, bw + 0.6, 0.22, fmt(val), size=10, bold=True, color=NAVY,
                align=PP_ALIGN.CENTER, font=NUM)
        textbox(slide, bx - 0.3, base + 0.03, bw + 0.6, 0.2, lab, size=8, color=NOTE, align=PP_ALIGN.CENTER)
        if sub_values is not None:
            textbox(slide, bx + bw + 0.02, base - 0.30, 0.75, 0.3, f'{sub_label}\n{fmt(sub_values[i])}', size=7.5,
                    bold=True, color=BLUE, line_sp=1.0)
    rect(slide, x, base, w, 0.012, fill=NOTE)


def service_cards(slide, y, cards, h=4.02, photo_h=1.78, x=L, w=CW, gap=0.12):
    """事業・サービスのカード（上＝写真か図、番号バッジ、見出し、売上等の一言、説明）。cards: [(画像, 見出し, 一言, 説明)]

    画像が .png（図・画面）なら fit_pic で切らずに収め、写真（.jpg）なら photo_tile で枠いっぱいに置く。
    """
    cw = (w - gap * (len(cards) - 1)) / len(cards)
    for i, (img, head, sub, body) in enumerate(cards):
        cx = x + i * (cw + gap)
        rect(slide, cx, y, cw, h, fill=WHITE, line=GREY)
        if img and img.lower().endswith('.png'):
            fit_pic(slide, img, cx, y, cw, photo_h, bg=ICE, pad=0.10)
        else:
            photo_tile(slide, img, cx, y, cw, photo_h, line=None)
        badge(slide, cx + 0.14, y + photo_h - 0.25, 0.50, f'{i + 1:02d}', size=13)
        textbox(slide, cx + 0.14, y + photo_h + 0.34, cw - 0.28, 0.30, head, size=12, bold=True, color=NAVY)
        textbox(slide, cx + 0.14, y + photo_h + 0.66, cw - 0.28, 0.24, sub, size=9, bold=True, color=BLUE)
        textbox(slide, cx + 0.14, y + photo_h + 0.96, cw - 0.28, h - photo_h - 1.02, body, size=9, color=BODY,
                line_sp=1.15)


def case_cards(slide, y, cases, h=1.92, x=L, w=CW, gap=0.15):
    """実績・事例のカード（CASE 1〜3）。cases: [(見出し, 相手先｜時期, 本文)]。数字は出典を注記に書く。"""
    cw = (w - gap * (len(cases) - 1)) / len(cases)
    for i, (head, sub, body) in enumerate(cases):
        cx = x + i * (cw + gap)
        rect(slide, cx, y, cw, h, fill=WHITE, line=GREY)
        rect(slide, cx, y, 0.06, h, fill=BLUE)
        textbox(slide, cx + 0.18, y + 0.08, 1.2, 0.2, f'CASE {i + 1}', size=9, bold=True, color=BLUE, font=NUM)
        textbox(slide, cx + 0.18, y + 0.28, cw - 0.3, 0.28, head, size=11.5, bold=True, color=NAVY)
        textbox(slide, cx + 0.18, y + 0.56, cw - 0.3, 0.22, sub, size=8.5, color=NOTE)
        textbox(slide, cx + 0.18, y + 0.82, cw - 0.32, h - 0.87, body, size=8.8, color=BODY, line_sp=1.12)


def meaning_band(slide, y, items, head='買手にとっての意味（弊社の評価）', h=1.10, x=L, w=CW):
    """頁の結論帯（紺地）：✓＋買手から見た価値を2〜3点。見出しに「弊社の評価」と明記し事実と区別する。"""
    rect(slide, x, y, w, h, fill=NAVY)
    textbox(slide, x + 0.21, y + 0.10, 5.0, 0.28, head, size=11, bold=True, color=ACC_L)
    mw = (w - 0.42) / len(items)
    for i, t in enumerate(items):
        ix = x + 0.21 + i * mw
        textbox(slide, ix, y + 0.40, 0.3, 0.5, '✓', size=15, bold=True, color=ACC_L)
        textbox(slide, ix + 0.30, y + 0.44, mw - 0.42, h - 0.50, t, size=10, bold=True, color=WHITE, line_sp=1.1)


def fmt(v, dash='－'):
    """数値を 1,234 / △1,234 形式へ。None は dash。"""
    if v is None:
        return dash
    if isinstance(v, str):
        return v
    v = int(round(v))
    return f'△{abs(v):,}' if v < 0 else f'{v:,}'


def pct(v, dash='－', nd=1):
    if v is None or v == '':
        return dash
    s = f'{abs(v) * 100:.{nd}f}%'
    return ('△' + s) if v < 0 else s


def k(v):
    """円 → 千円（四捨五入）。案件マスターは円単位で持つため表示時に変換する。"""
    return None if v is None else int(round(v / 1000))
