# -*- coding: utf-8 -*-
"""ピー・アイ・スクエア株式会社 初回面談資料のビルドスクリプト。

STOP社の初回面談資料（当社フォーマット）を複製し、「貴社への理解」「候補先企業」を差し替える。
当社紹介・今後のステップ・Appendix の頁は STOP 版をそのまま使う。

    python build_first_meeting_deck.py <STOP社御中_初回面談資料.pptx> <出力.pptx>

出典：公式サイト https://www.pisquare.co.jp/（2026-12-09 取得）、登記事項証明書（2026-12-08）、
      信用調査資料（2026-11-02 調査、社内限。資料上に調査会社名は出さない）。
"""
import copy
import os
import sys

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.join(HERE, '..', '.claude', 'skills', 'ma-deal-docs', 'scripts')
sys.path.insert(0, SKILL)
from im_builder import (duplicate_slide, fix_broken_pictures, force_white_headers,  # noqa: E402
                        strip_red_banners)
from im_paste import scrub_doc_props  # noqa: E402
from pptx_table import check_tables, set_cell  # noqa: E402

IMG = os.path.join(HERE, '素材')

# ---------------------------------------------------------------- 色・書体（STOP版から採取）
NAVY = RGBColor(0x08, 0x2E, 0x67)
BORDER = RGBColor(0xCB, 0xD9, 0xE5)
PALE = RGBColor(0xED, 0xF2, 0xF5)
LBLUE = RGBColor(0xEC, 0xF3, 0xFA)
BLUEB = RGBColor(0x03, 0x5A, 0x96)
TXT = RGBColor(0x1A, 0x29, 0x39)
NOTE = RGBColor(0x5A, 0x66, 0x70)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
JP = '游ゴシック'
NO_STYLE = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'   # 表スタイル：なし・罫線なし

X0, XW = 0.49, 10.73          # 本文の左端・幅（STOP版と同じ）
LX, LW = 0.49, 5.33           # 2カラム左
RX, RW = 6.02, 5.20           # 2カラム右


# ---------------------------------------------------------------- 文字の部品
def _font(run, size, bold=False, color=TXT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:latin', 'a:ea'):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set('typeface', JP)


def _fill_tf(tf, paras, size, bold, color, align, lsp):
    """paras: [str | [(text, {size,bold,color})...]]"""
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.line_spacing = lsp
        runs = p if isinstance(p, list) else [(p, {})]
        for t, o in runs:
            r = para.add_run()
            r.text = t
            _font(r, o.get('size', size), o.get('bold', bold), o.get('color', color))


def tb(slide, x, y, w, h, paras, size=10, bold=False, color=TXT, align=PP_ALIGN.LEFT,
       anchor=MSO_ANCHOR.TOP, lsp=1.12):
    if isinstance(paras, str):
        paras = [paras]
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    _fill_tf(tf, paras, size, bold, color, align, lsp)
    return box


def shp(slide, x, y, w, h, fill=None, line=None, lw=0.8, kind=MSO_SHAPE.ROUNDED_RECTANGLE, adj=0.11):
    sp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        sp.adjustments[0] = adj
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
    sp.shadow.inherit = False
    return sp


def header_bar(slide, x, y, w, text, h=0.31, size=12):
    shp(slide, x, y, w, h, fill=NAVY)
    tb(slide, x + 0.15, y, w - 0.3, h, text, size=size, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)


def badge(slide, x, y, text, w=0.42, h=0.34, size=11):
    shp(slide, x, y, w, h, fill=NAVY)
    tb(slide, x, y, w, h, text, size=size, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
       anchor=MSO_ANCHOR.MIDDLE)


def confirm_band(slide, text, y=6.78, h=0.58):
    """STOP版の「ご確認事項」帯と同じ体裁。"""
    shp(slide, X0, y, XW, h, fill=LBLUE, line=BLUEB, lw=1.0)
    shp(slide, X0, y, 1.54, h, fill=NAVY)
    shp(slide, X0 + 1.34, y, 0.20, h, fill=NAVY, kind=MSO_SHAPE.RECTANGLE)
    tb(slide, X0 + 0.1, y, 1.28, h, 'ご確認事項', size=10.7, bold=True, color=WHITE,
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    tb(slide, X0 + 1.69, y + 0.02, XW - 1.85, h - 0.04, text, size=10.5, bold=True, color=TXT,
       anchor=MSO_ANCHOR.MIDDLE, lsp=1.05)


# ---------------------------------------------------------------- 表の部品
def _cell_border(cell, color='CBD9E5', w=6350):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'):
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)
    for i, tag in enumerate(('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB')):
        ln = etree.Element(qn(tag), w=str(w), cap='flat', cmpd='sng', algn='ctr')
        sf = etree.SubElement(ln, qn('a:solidFill'))
        etree.SubElement(sf, qn('a:srgbClr'), val=color)
        etree.SubElement(ln, qn('a:prstDash'), val='solid')
        tcPr.insert(i, ln)


def table(slide, x, y, col_w, rows, row_h, size=8.5, header=True, first_col=True,
          group_rows=(), heights=None):
    """rows: [[cell...]]。cell は str か (str, opts)。group_rows は全列結合の小見出し行。"""
    nr, nc = len(rows), len(col_w)
    gf = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(col_w)), Inches(row_h * nr))
    t = gf.table
    tblPr = t._tbl.tblPr
    tblPr.set('firstRow', '0')
    tblPr.set('bandRow', '0')
    sid = tblPr.find(qn('a:tableStyleId'))
    if sid is None:
        sid = etree.SubElement(tblPr, qn('a:tableStyleId'))
    sid.text = NO_STYLE
    for i, w in enumerate(col_w):
        t.columns[i].width = Inches(w)
    for ri in range(nr):
        t.rows[ri].height = Inches(heights[ri] if heights else row_h)
    for ri, row in enumerate(rows):
        is_head = header and ri == 0
        is_group = ri in group_rows
        if is_group:
            t.cell(ri, 0).merge(t.cell(ri, nc - 1))
        for ci in range(nc):
            cell = t.cell(ri, ci)
            if is_group and ci > 0:
                _cell_border(cell)
                continue
            val = row[ci] if ci < len(row) else ''
            opts = {}
            if isinstance(val, tuple):
                val, opts = val
            if is_head or is_group:
                fill, color, bold = (NAVY, WHITE, True) if is_head else (LBLUE, NAVY, True)
            elif first_col and ci == 0:
                fill, color, bold = PALE, NAVY, True
            else:
                fill, color, bold = WHITE, TXT, False
            fill = opts.get('fill', fill)
            color = opts.get('color', color)
            bold = opts.get('bold', bold)
            _cell_border(cell)
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
            tf = cell.text_frame
            tf.word_wrap = True
            for p in list(tf.paragraphs)[1:]:
                p._p.getparent().remove(p._p)
            lines = str(val if val != '' else '　').split('\n')
            align = opts.get('align', PP_ALIGN.CENTER if is_head else PP_ALIGN.LEFT)
            _fill_tf(tf, lines, opts.get('size', size), bold, color, align, 1.0)
            cell.margin_left = cell.margin_right = Inches(0.06)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    return gf


# ---------------------------------------------------------------- 既存図形の差し替え
def set_paras(shape, lines, tmpl=None):
    """既存テキストの書式（段落・最初のラン）を保ったまま行を差し替える。
    tmpl: 各行が使う元段落の番号（省略時は同じ番号、超えたら最後の段落）。"""
    body = shape.text_frame._txBody
    src = body.findall(qn('a:p'))
    for p in src:
        body.remove(p)
    for i, line in enumerate(lines):
        k = tmpl[i] if tmpl else min(i, len(src) - 1)
        p = copy.deepcopy(src[k])
        for br in p.findall(qn('a:br')):
            p.remove(br)
        for fld in p.findall(qn('a:fld')):
            p.remove(fld)
        runs = p.findall(qn('a:r'))
        if not runs:
            r = etree.SubElement(p, qn('a:r'))
            end = p.find(qn('a:endParaRPr'))
            rpr = copy.deepcopy(end) if end is not None else etree.Element(qn('a:rPr'))
            rpr.tag = qn('a:rPr')
            r.append(rpr)
            etree.SubElement(r, qn('a:t'))
            if end is not None:
                p.remove(end)
                p.append(end)
            runs = [r]
        runs[0].find(qn('a:t')).text = line
        for r in runs[1:]:
            p.remove(r)
        body.append(p)


def by_id(slide, sid):
    for sh in slide.shapes:
        if sh.shape_id == sid:
            return sh
    raise KeyError(sid)


def by_name(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(name)


def replace_run_text(slide, old, new):
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if old in r.text:
                        r.text = r.text.replace(old, new)


def clear_body(slide):
    """タイトル・字幕プレースホルダと右上のセクション名だけを残す。"""
    for sh in list(slide.shapes):
        if sh.is_placeholder and sh.placeholder_format.idx in (0, 1):
            continue
        if sh.has_text_frame and sh.text_frame.text.strip() in ('貴社への理解', '候補先企業に関して') \
                and sh.left > Inches(8.5):
            continue
        sh._element.getparent().remove(sh._element)


def set_title_lead(slide, title, lead):
    for sh in slide.placeholders:
        if sh.placeholder_format.idx == 0:
            set_paras(sh, [title])
        elif sh.placeholder_format.idx == 1:
            set_paras(sh, [lead])


def prune_rels(prs):
    """削除した画像・グラフの関係を切り、旧案件の画像がファイル内に残らないようにする。"""
    R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    drop_types = ('/image', '/chart', '/oleObject', '/package', '/hdphoto', '/media')
    n = 0
    for s in prs.slides:
        used = set()
        for el in s._element.iter():
            for a in ('embed', 'id', 'link'):
                v = el.get('{%s}%s' % (R, a))
                if v:
                    used.add(v)
        for rid, rel in list(s.part.rels.items()):
            if rid not in used and rel.reltype.endswith(drop_types):
                s.part.drop_rel(rid)
                n += 1
    return n


def set_notes(slide, text):
    tf = slide.notes_slide.notes_text_frame
    tf.text = text


SOURCES = ('出典（公開情報等、2026年12月9日確認）\n'
           'https://www.pisquare.co.jp/\n'
           '登記事項証明書（2026年12月8日取得）\n'
           '財務数値は2023〜2025年12月期の決算情報に基づく当社整理（千円未満切捨て）')


# ================================================================ 本体
def build(src, out):
    prs = Presentation(src)
    fix_broken_pictures(prs)
    strip_red_banners(prs)
    force_white_headers(prs)

    # --- 構造：事業詳細3頁・伺いたい事項1頁を追加（STOP版の13〜17頁を土台にする）
    # 0始まり：12会社概要 13財務 14事業概要 15主な歩み 16強み・確認事項
    duplicate_slide(prs, 14, after=14)   # 15 事業詳細①
    duplicate_slide(prs, 14, after=15)   # 16 事業詳細②
    duplicate_slide(prs, 14, after=16)   # 17 事業詳細③
    # 18 主な歩み（元15） 19 強み（元16）
    duplicate_slide(prs, 19, after=19)   # 20 伺いたい事項
    S = prs.slides

    # ------------------------------------------------------------ 表紙・目次
    cover = S[0]
    replace_run_text(cover, '株式会社STOP', 'ピー・アイ・スクエア株式会社')
    for sh in cover.shapes:   # 社名が長く「御中」が折り返すため枠を広げる
        if sh.has_text_frame and '御中' in sh.text_frame.text:
            sh.width = Inches(7.5)
    for sh in cover.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip().startswith('2026年'):
            set_paras(sh, ['2026年12月●日'])
    replace_run_text(S[2], '成約事例に関して', '候補先企業に関して')

    # ------------------------------------------------------------ 13 会社概要
    s = S[12]
    set_title_lead(s, '会社概要',
                   '1991年設立、創業35年の独立系ソフトウェア開発会社。横浜駅西口・秋葉原の2拠点で、業務系・Web・'
                   'スマホアプリから組込み・ハードウェア、Webデザインまでを一貫して手掛ける。')
    tshape = [sh for sh in s.shapes if sh.has_table][0]
    t = tshape.table
    rows = [
        ('会社名', ['ピー・アイ・スクエア株式会社']),
        ('本社所在地', ['神奈川県横浜市神奈川区鶴屋町三丁目29番地3', '（本社機能：横浜デザインルーム 久保田ビル3F）']),
        ('資本金', ['10,000千円（発行済株式総数 200株）']),
        ('設立', ['1991年3月29日（創業35年）']),
        ('役員', None),
        ('株主', ['守屋 光博 様ほか（株主構成の詳細は要確認）']),
        ('事業内容', ['業務系・Web・スマホアプリ開発、組込みソフト・', 'ハードウェア開発、Webデザイン、カスタマーサポート']),
        ('拠点', ['横浜デザインルーム（JR横浜駅西口 徒歩4分）', '東京事務所（千代田区外神田／JR秋葉原駅 徒歩7分）']),
        ('従業員数', ['23名（うち女性5名）※公式サイト掲載']),
        ('許認可・認証', ['労働者派遣事業 許可（派14-302094）', 'プライバシーマーク（第10823408号）']),
        ('主な取引実績', ['NECネクサソリューションズ、富士通フロンテック、', 'DTS、東光高岳、防衛省 防衛装備庁 ほか']),
        ('関係会社', ['株式会社アンビエンス（2005年設立）']),
        ('URL', ['https://www.pisquare.co.jp/']),
    ]
    LINE, PAD = 0.175, 0.12
    for ri, (label, val) in enumerate(rows):
        set_cell(t.cell(ri, 0), label, size=10)
        if val is None:
            set_cell(t.cell(ri, 1), '代表取締役\n取締役\n取締役', size=10, margins=(0.12, 0.02, 0.01, 0.01))
            set_cell(t.cell(ri, 2), '守屋 光博 様\n吉田 圭介 様\n前川 弘樹 様', size=10, margins=(0.12, 0.02, 0.01, 0.01))
            n = 3
        else:
            set_cell(t.cell(ri, 1), '\n'.join(val), size=10, margins=(0.12, 0.02, 0.01, 0.01))
            n = len(val)
        t.rows[ri].height = Inches(LINE * n + PAD)
    tshape.height = sum(r.height for r in t.rows)
    # STOP社のロゴ画像を外し、貴社サイトの写真に差し替え
    for sh in list(s.shapes):
        if sh.shape_type == 13:
            sh._element.getparent().remove(sh._element)
    s.shapes.add_picture(os.path.join(IMG, 'img_company1.jpg'), Inches(6.05), Inches(1.80), Inches(2.13))
    s.shapes.add_picture(os.path.join(IMG, 'img_company4.jpg'), Inches(8.28), Inches(1.80), Inches(2.13))
    s.shapes.add_picture(os.path.join(IMG, 'logo.png'), Inches(10.58), Inches(1.84), Inches(0.55))
    tb(s, 6.05, 3.42 - 0.03, 4.40, 0.16, '横浜デザインルーム（本社機能）　※貴社公式サイトより', size=7.5, color=NOTE)
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() == '財務データ':
            set_paras(sh, ['業績推移（単位：千円）'])
            sh.top = Inches(3.62)
    ch = [sh for sh in s.shapes if sh.has_chart][0]
    ch.top = Inches(4.02)
    cd = CategoryChartData()
    cd.categories = ['2020/12期', '2021/12期', '2022/12期', '2023/12期', '2024/12期', '2025/12期']
    cd.add_series('売上高', [407155000, 366830000, 361432000, 398844000, 339014000, 315905000])
    cd.add_series('経常利益', [12349000, 30812000, 11191000, 13927000, 7051000, 2945000])
    ch.chart.replace_data(cd)
    xml = ch.chart._chartSpace
    for ax in xml.iter(qn('c:valAx')):
        sc = ax.find(qn('c:scaling'))
        mx, mn = sc.find(qn('c:max')), sc.find(qn('c:min'))
        if ax.find(qn('c:axPos')).get('val') == 'l':
            mx.set('val', '800000000'); mn.set('val', '0')
        else:   # 経常利益（第2軸）は棒の上に線が来る位置に置き、目盛は出さない
            mx.set('val', '40000000'); mn.set('val', '-50000000')
            ax.find(qn('c:tickLblPos')).set('val', 'none')
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 14 財務内容
    s = S[13]
    set_title_lead(s, '財務内容',
                   '直近6期の売上高は3.2〜4.1億円で推移し、全期で黒字を確保。売上総利益率は70%台へ上昇した一方、'
                   '2024年12月期以降は減収減益。純資産195,075千円・実質無借金と財務基盤は厚い。')
    pl, bs = [sh.table for sh in s.shapes if sh.has_table]
    pl_rows = [
        ['（単位：千円）', '2023年12月期\n（12か月）', '2024年12月期\n（12か月）', '2025年12月期\n（12か月）'],
        ['売上高', '398,844', '339,014', '315,905'],
        ['売上原価', '150,903', '96,768', '93,310'],
        ['売上総利益', '247,941', '242,245', '222,595'],
        ['　売上総利益率', '62.2%', '71.5%', '70.5%'],
        ['販売費及び一般管理費', '236,056', '235,629', '220,179'],
        ['営業利益', '11,884', '6,615', '2,415'],
        ['　営業利益率', '3.0%', '2.0%', '0.8%'],
        ['経常利益', '13,927', '7,051', '2,945'],
        ['当期純利益', '9,832', '5,867', '2,346'],
        ['期末従業員数（名）', '28', '23', '24'],
    ]
    bs_rows = [
        ['（単位：千円）', '2023年12月末', '2024年12月末', '2025年12月末'],
        ['現金及び預金', '96,808', '69,149', '68,386'],
        ['売掛金', '44,152', '32,505', '31,386'],
        ['保険積立金', '60,238', '69,269', '84,157'],
        ['その他流動資産', '4,109', '6,031', '7,347'],
        ['固定資産', '65,085', '73,514', '66,927'],
        ['　うち有形固定資産', '38,022', '36,599', '36,012'],
        ['資産合計', '270,393', '250,468', '258,204'],
        ['買掛金・未払金', '31,687', '16,363', '25,687'],
        ['借入金', '31,098', '23,090', '22,282'],
        ['その他負債', '20,747', '18,286', '15,160'],
        ['純資産', '186,861', '192,728', '195,075'],
        ['　自己資本比率', '69.1%', '76.9%', '75.6%'],
    ]
    for tbl, data in ((pl, pl_rows), (bs, bs_rows)):
        for ri, row in enumerate(data):
            for ci, v in enumerate(row):
                # 数値セルは文字色を本文色に揃える（STOP版の赤字書式を引き継がない）
                set_cell(tbl.cell(ri, ci), v, color=TXT if ri > 0 and ci > 0 else None)
    pts = by_name(s, 'TextBox 56')
    set_paras(pts, [
        '財務面のポイント',
        '・2020〜2025年12月期の6期すべてで黒字を確保。直近のピークは2021年12月期の営業利益26,441千円（営業利益率7.2%）',
        '・外注費は150,808千円（2023年12月期）→88,929千円（2025年12月期）へ減少し、売上総利益率は62.2%→70.5%へ上昇',
        '・現預金68,386千円に対し借入金22,282千円で実質無借金。保険積立金84,157千円、投資有価証券・出資金等も保有',
    ], tmpl=[0, 1, 1, 1])
    set_paras(by_name(s, 'TextBox 52'),
              ['進行期（2026年12月期）の着地見込み／役員報酬・保険積立金（解約返戻金）・保有不動産の内容／賃借料・租税公課の内訳'])
    set_paras(by_name(s, 'TextBox 57'),
              ['※2020〜2022年12月期を含む6期の推移は「会社概要」頁のグラフを参照。千円未満の端数処理により合計が一致しない場合があります'])
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 15 事業概要・提供サービス
    s = S[14]
    set_title_lead(s, '事業概要・提供サービス',
                   'ソフトウェア受託開発が売上の大半を占め、業務系システムと組込み（遊技機の表示制御・計測機器）を二本柱に、'
                   'ハード設計からWebデザイン・保守サポートまで部門横断で提供する「ワンストップ型」の開発会社と認識。')
    set_paras(by_id(s, 10), ['主な事業領域（公式サイト・公開情報）'])
    cards = [
        (14, 15, '業務系システム', ['基幹・Web・クラサバ・', 'AWSサーバレスの受託開発']),
        (19, 20, 'スマホ・端末アプリ', ['iOS・Android（Flutter）、', 'ハンディ端末・POS']),
        (24, 25, '組込みソフト', ['4〜32bit CPUの通信・', '画像制御ファームウェア']),
        (29, 30, 'ハードウェア', ['回路設計・基板製造から', '部品実装・少量生産まで']),
        (34, 35, 'Webデザイン', ['Web・CI・キャラクター・', 'パンフレット等の制作']),
        (39, 40, 'カスタマーサポート', ['ヘルプデスク・教育等を', '「1.5次対応」で提供']),
    ]
    for tid, did, title, desc in cards:
        set_paras(by_id(s, tid), [title])
        set_paras(by_id(s, did), desc)
    set_paras(by_id(s, 44), ['顧客（メーカー・大手SIer・エンドユーザー）'])
    set_paras(by_id(s, 47), ['ピー・アイ・スクエア社（設計・開発・保守）'])
    set_paras(by_id(s, 48), ['システム部／開発部／営業部／デザイン部／CS'])
    set_paras(by_id(s, 51), ['協力会社・開発パートナー'])
    set_paras(by_id(s, 52), ['請負（持ち帰り開発）が中心と認識', '繁忙時は協力会社と連携（外注比率は要確認）'])
    set_paras(by_id(s, 54), ['※部門別の売上構成、請負／SES／保守の比率は要確認'])
    set_paras(by_id(s, 59), ['部門別（業務系／組込み／デザイン）の売上・粗利構成／主要顧客との取引形態（元請・二次請）／請負とSESの比率等'])
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 16 事業詳細①：システム部
    s = S[15]
    clear_body(s)
    set_title_lead(s, '事業詳細①　業務系・Webシステム開発',
                   'PCアプリからクラサバ・Web・スマホ・AWSサーバレスまで「特定の分野に特化しない」方針で幅広く対応。'
                   '公営競技や自動検針など、止められない社会インフラ系システムで実績を重ねていると認識。')
    header_bar(s, LX, 1.84, LW, '開発領域（システム部）')
    header_bar(s, RX, 1.84, RW, '主な開発実績（公式サイト掲載）')
    table(s, LX, 2.24, [1.40, 3.93], [
        ['区分', '主な内容'],
        ['PCアプリケーション', 'RS232/485・USB・Bluetooth経由で各種機器を制御するスタンドアローン型アプリ'],
        ['スマホ・PDA\nハンディ・POS', 'Android／iOS（Flutter/Dartで同時開発）、WindowsCE等。端末から直接DBを操作する独自ミドルウェア'],
        ['クライアントサーバ', 'フォールトトレラント／クラスタサーバを軸にした、ミッションクリティカルな自動検針システム'],
        ['イントラWeb', '独自ロジックでリアルタイム集計を行うポイントシステム、クラウドを活用した経理系システム'],
        ['オープンWeb', '独自の検索手法による一般ユーザー向け商品検索、メーカー・卸・小売をつなぐSCMシステム'],
        ['サーバレス', 'AWS（Lambda・Cognito・S3・DynamoDB・API Gateway）でWebAPI・フロントまで構築'],
        ['AIの利活用', '画像処理・自然言語処理の識別／生成モデルを研究（CNN・GAN・Transformer・BERT、TensorFlow・PyTorch）'],
    ], 0.47, heights=[0.26] + [0.47] * 7)
    table(s, RX, 2.24, [1.62, 3.58], [
        ['開発実績', '概要／システム環境'],
        ['公営競技場用\nトータリゼーション', 'JRA・地方競馬・オートレース・競輪の場内／場外システム（主に通信系）｜Unix/Linux・Java'],
        ['水道メータ自動検針\n（大口需要家向け）', '電話回線で設定日時に自動検針し、上位システムへ送信｜Windows/Linux・C#/C++'],
        ['経営コックピット', '経営実態を可視化し、経営者が異変を一目で察知できるシステム｜Web・VB.net'],
        ['レンタル業基幹システム', '販売・回収・貸出中の状況を統合管理、顧客向けWebサイトも構築｜Spring/Java'],
        ['ファームウェア書込み\nライン向けツール', '書込み・セルフテスト・BLE電波チェック・結果出力をワンクリック化｜C#・WPF'],
        ['センサー計測\nスマホアプリ', 'BLEでセンシングしたデータからスコア・アドバイスを算出しグラフ表示｜Flutter/Dart'],
        ['3Dデータ可視化ツール', 'センサー値をRBF補間し、3Dモデル上にヒートマップ表示｜Python・SciPy'],
    ], 0.47, heights=[0.26] + [0.47] * 7)
    shp(s, X0, 5.92, XW, 0.76, fill=LBLUE, line=BORDER, lw=0.8)
    tb(s, X0 + 0.18, 5.97, XW - 0.36, 0.68, [
        [('技術スタック（公式サイト掲載）', {'bold': True, 'color': NAVY, 'size': 9.5})],
        [('言語　', {'bold': True, 'color': BLUEB}), ('Java／PHP／Python／Ruby／Perl／Dart／C／C++／C#／VB.Net／JavaScript／HTML・CSS', {})],
        [('FW　', {'bold': True, 'color': BLUEB}), ('Spring／Symfony／CakePHP／Rails／Flask／WordPress／EC-CUBE／Flutter／.NET Framework', {})],
        [('基盤　', {'bold': True, 'color': BLUEB}), ('AWS／Firebase／Linux／Windows Server／HP-UX／Raspberry Pi／FreeRTOS　', {}),
         ('ツール　', {'bold': True, 'color': BLUEB}), ('Git・GitLab／Redmine／Backlog／Slack', {})],
    ], size=8.5, lsp=1.05)
    confirm_band(s, '現在の主要案件と継続年数／保守・運用契約（継続収益）の有無と比率／'
                    '開発言語別の要員構成／AI活用の取組状況')
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 17 事業詳細②：組込み・ハード
    s = S[16]
    clear_body(s)
    set_title_lead(s, '事業詳細②　組込み・ハードウェア開発',
                   '4〜32bit CPU上の通信制御・画像制御を中核とするファームウェア開発に加え、回路設計から基板製造・部品実装・'
                   '少量生産まで対応。ソフトとハードの両面から提案できる点は、受託開発会社として希少な体制と認識。')
    header_bar(s, LX, 1.84, LW, '組込みの対応技術（開発部）')
    table(s, LX, 2.22, [1.15, 4.18], [
        ['対象CPU', '4〜32ビット（ARM・SH・H8・NEC製マイコン等）'],
        ['言語／OS', 'C・アセンブラ／μITRON・Linux・WindowsCE'],
        ['通信制御', 'スペクトラム拡散方式・Bluetooth・同期／非同期・HDLC等の各種プロトコル'],
        ['画像制御', '画像制御デバイス（VDP等）を用いたアニメーション・3D表示'],
        ['周辺領域', '組込みLinux OSの販売・サポート、PC側のUSBドライバ開発'],
    ], 0.34, header=False)
    header_bar(s, LX, 4.04, LW, 'ハードウェア開発（営業部）')
    steps = ['回路設計', 'アートワーク\n（基板設計）', '基板製造', '部品実装', '少量生産']
    sw = (LW + 0.12 * 4) / 5
    for i, st in enumerate(steps):
        kind = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        x = LX + i * (sw - 0.12)
        shp(s, x, 4.43, sw, 0.46, fill=NAVY if i % 2 == 0 else BLUEB, kind=kind)
        tb(s, x + (0.10 if i == 0 else 0.20), 4.43, sw - 0.32, 0.46, st.split('\n'), size=8.5, bold=True,
           color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, lsp=0.95)
    tb(s, LX, 4.97, LW, 0.42,
       'アプリ・組込みソフトのどちらかに特化せず、ハードウェアまでカバーすることで顧客ニーズを的確に捉えて提案（公式サイトより）',
       size=8.5, color=TXT)
    for i, (f, cap) in enumerate((('img_sales_results_01.jpg', 'メータカウンタ'),
                                   ('img_sales_results_02.jpg', '心電計リーダ'))):
        x = LX + i * 1.62
        s.shapes.add_picture(os.path.join(IMG, f), Inches(x), Inches(5.42), Inches(1.50), Inches(1.08))
        tb(s, x, 6.52, 1.50, 0.18, cap, size=7.5, color=NOTE, align=PP_ALIGN.CENTER)
    shp(s, LX + 3.30, 5.42, LW - 3.30, 1.08, fill=LBLUE, line=BORDER)
    tb(s, LX + 3.40, 5.47, LW - 3.50, 1.00, [
        [('ここに注目', {'bold': True, 'color': NAVY, 'size': 9})],
        '量産品の品質要求に応える組込み実績と、試作〜少量生産を支えるハード設計力を併せ持つ',
    ], size=8, lsp=1.05)
    header_bar(s, RX, 1.84, RW, '主な実績（公式サイト掲載）')
    table(s, RX, 2.22, [1.55, 3.65], [
        ['組込みソフト（開発部）', ''],
        ['パチンコ・スロット\n表示制御ソフト', '遊技機の表示ソフト。LCD表示器をSH・VDPで制御'],
        ['電力・水道メータ\n／表示器', '大口・小口需要を含む公共用の電力・水道メータと表示器（NEC16ビットCPU）'],
        ['NCU（回線接続器）', 'ガスメーター自動検針用。ホストから電話回線への接続を制御（ノーリンキング含む）'],
        ['心電図モニタ', '心電図レコーダの波形を電磁結合で受信しLCDに表示（NEC8ビットCPU）'],
        ['自転車用速度メータ', '速度・回転数の2信号を1本の無線通信路で伝送し、衝突を補正計算'],
        ['地上デジタルチューナー', '地上波デジタルチューナーの開発'],
        ['ハードウェア・装置（営業部）', ''],
        ['制御コマンド\nモニタリングユニット', 'PCからUSB→中継ユニット→RS485経由で、最大10台のターゲット上の制御コマンドを監視'],
        ['メータカウンタ', 'テナントビルの子メータを計数し、携帯アプリ×赤外線で検針。時間帯別使用量で省電力分析（ASPも構築）'],
        ['心電計リーダ', 'レコーダのデータをPCへ吸上げ・伝送。ハード・ファーム・USBドライバを担当'],
        ['カネボウ\nビューティビジョン', '百貨店化粧品カウンターのカウンセリングシステム。肌画像の拡大表示・水分／脂分分析（FPGA）'],
    ], 0.37, header=False, group_rows=(0, 7), heights=[0.26] + [0.37] * 6 + [0.26] + [0.40] * 4)
    confirm_band(s, '遊技機関連の受注比率と顧客構成／機種開発サイクルと受注の平準化／'
                    'ハード製造の外注先・在庫の有無')
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 18 事業詳細③：デザイン・サポート・その他
    s = S[17]
    clear_body(s)
    set_title_lead(s, '事業詳細③　デザイン・サポート・その他の取り組み',
                   'システム部と連携したWebデザイン・CI・キャラクター制作、窓口と実対応を一体化した「1.5次対応」のサポートに加え、'
                   '省エネ・検針分野の研究開発、革製品EC、地域の子ども支援など多面的に事業と社会貢献を展開。')
    header_bar(s, LX, 1.84, LW, 'Webデザイン（デザイン部）')
    s.shapes.add_picture(os.path.join(IMG, 'img_design_results_baystarsec.jpg'),
                         Inches(LX), Inches(2.22), Inches(LW))
    tb(s, LX, 3.86, LW, 0.92, [
        [('提供範囲　', {'bold': True, 'color': BLUEB}),
         ('コンサルティング／コンテンツ企画・制作／デザイン制作／WEBサイト構築／ドメイン取得・サーバホスティング／保守', {})],
        [('主な実績　', {'bold': True, 'color': BLUEB}),
         ('横浜DeNAベイスターズ公式WEBショップ（システム部と連携し開発・運用・CSまで）、'
          'サトー住建様（町田市、Web＋ロゴ・名刺・封筒のCI）、京葉食品コンビナート様・京葉ユーティリティ様（船橋市、キャラクターデザイン）', {})],
    ], size=8.5, lsp=1.08)
    header_bar(s, LX, 4.86, LW, 'カスタマーサポート（1.5次対応）')
    shp(s, LX, 5.25, 1.20, 0.50, fill=PALE, line=BORDER)
    tb(s, LX, 5.25, 1.20, 0.50, ['1次対応', '（窓口）'], size=8.5, bold=True, color=NAVY,
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, lsp=0.95)
    tb(s, LX + 1.20, 5.25, 0.25, 0.50, '→', size=11, bold=True, color=NOTE, align=PP_ALIGN.CENTER,
       anchor=MSO_ANCHOR.MIDDLE)
    shp(s, LX + 1.45, 5.25, 1.20, 0.50, fill=PALE, line=BORDER)
    tb(s, LX + 1.45, 5.25, 1.20, 0.50, ['2次対応', '（実対応）'], size=8.5, bold=True, color=NAVY,
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, lsp=0.95)
    tb(s, LX, 5.77, 2.65, 0.18, '一般的なサービス体制', size=7.5, color=NOTE, align=PP_ALIGN.CENTER)
    tb(s, LX + 2.70, 5.25, 0.30, 0.50, '⇒', size=14, bold=True, color=BLUEB, align=PP_ALIGN.CENTER,
       anchor=MSO_ANCHOR.MIDDLE)
    shp(s, LX + 3.05, 5.25, LW - 3.05, 0.50, fill=NAVY)
    tb(s, LX + 3.05, 5.25, LW - 3.05, 0.50, ['1.5次対応', '（窓口＋実対応を一体化）'], size=8.5, bold=True,
       color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, lsp=0.95)
    tb(s, LX + 3.05, 5.77, LW - 3.05, 0.18, '貴社の目指すサービス体制', size=7.5, color=NOTE, align=PP_ALIGN.CENTER)
    tb(s, LX, 6.02, LW, 0.66, [
        [('対応例　', {'bold': True, 'color': BLUEB}),
         ('パッケージソフトメーカー・大手メーカーのヘルプデスク／展示会のインストラクタ／教育・指導', {})],
        '問い合わせ対応のスピード化を図り、顧客との関係強化と満足度向上を目指す方針',
    ], size=8.5, lsp=1.08)
    header_bar(s, RX, 1.84, RW, 'その他の取り組み・組織風土')
    others = [
        ('環境・省エネ領域', '2005年、環境事業を目的に株式会社アンビエンスを設立。2012年には自社企画の'
         '「デマンド連動型ピークカット検針請求システム」が横浜市の中小企業新技術・新製品開発支援事業に採用。'),
        ('革製品EC「KAWANOWA」', '2016年8月にECサイト「KAWANOWA（かわのわ）」を開設し、革製品のネット販売を開始。'
         '受託開発とは異なる自社サービスへの挑戦（事業上の位置付けは要確認）。'),
        ('地域貢献「みらいすくう横浜」', '2020年5月、コロナ禍の子どもを支援する取り組みとして開始。同年9月に取材を受け、'
         '12月にいただいた支援を全て届け終えてサービスを終了。'),
        ('人を大切にする組織風土', '毎月の全社マンスリーミーティング、国内外の社員旅行、フレッシュマンキャンプ、スポーツ交流会。'
         'フレックス制・在宅勤務・誕生日休暇などの制度も整備。'),
    ]
    for i, (ttl, body) in enumerate(others):
        y = 2.22 + i * 1.12
        shp(s, RX, y, RW, 1.04, fill=WHITE, line=BORDER)
        shp(s, RX, y + 0.12, 0.07, 0.80, fill=BLUEB, kind=MSO_SHAPE.RECTANGLE)
        tb(s, RX + 0.20, y + 0.08, RW - 0.32, 0.26, ttl, size=10.5, bold=True, color=NAVY)
        tb(s, RX + 0.20, y + 0.38, RW - 0.34, 0.64, body, size=8.5, lsp=1.08)
    confirm_band(s, 'デザイン部・サポート業務の売上規模と人員／KAWANOWA事業・アンビエンス社の位置付け／'
                    '福利厚生・人事制度の運用状況')
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 19 主な歩み・取引実績
    s = S[18]
    clear_body(s)
    set_title_lead(s, '主な歩み・取引実績',
                   '1991年の創業以来、横浜を本拠に東京事務所・横浜デザインルームを順次拡張。電機・社会インフラ・官公庁・'
                   '研究機関まで幅広い顧客との取引実績を重ね、2021年に創業30周年を迎えた。')
    header_bar(s, X0, 1.84, 6.40, '主な歩み（公式サイト・登記・公開情報）')
    hist = [
        ['時期', '主な出来事'],
        ['1991年3月', '横浜市神奈川区立町にて設立（代表取締役 守屋 光博 様）'],
        ['1993年', '事業拡張のため台町へ移転（1994年 資本金1,000万円へ増資）'],
        ['2000年', '東京事務所を千代田区飯田橋に開設'],
        ['2001年', '事業拡張のため本社を鶴屋町へ移転（2004年 東京事務所を秋葉原へ移転）'],
        ['2005年', '環境事業を目的に株式会社アンビエンスを設立／個人情報保護方針を制定'],
        ['2007年', '横浜デザインルームを開設'],
        ['2012年', '「デマンド連動型ピークカット検針請求システム」が横浜市の支援事業に採用'],
        ['2016年', '革製品EC「KAWANOWA」を開設'],
        ['2018年', '労働者派遣事業の許可を取得（派14-302094）'],
        ['2020年', 'コロナ禍の子ども支援「みらいすくう横浜」を実施'],
        ['2021年', '東京事務所を移転、横浜デザインルームを拡張／3月 創業30周年'],
        ['2026年', '27卒向け会社説明会を開催（新卒採用を継続）'],
    ]
    table(s, X0, 2.22, [1.05, 5.35], hist, 0.345, size=9, heights=[0.26] + [0.345] * 12)
    header_bar(s, 7.08, 1.84, 4.14, '取引実績（公式サイト掲載）')
    table(s, 7.08, 2.22, [1.02, 3.12], [
        ['電機・IT', 'NECネクサソリューションズ／富士通フロンテック／DTS／加賀電子／BOEジャパン／アテックス'],
        ['社会インフラ', '東光高岳／東光東芝メーターシステムズ／トータリゼータエンジニアリング'],
        ['官公庁・研究機関', '防衛省 防衛装備庁／産業技術総合研究所／九州大学／吉田秀雄記念事業財団'],
        ['その他', '横浜DeNAベイスターズ／サークランド／カナジュウ・コーポレーション ほか'],
    ], 0.62, size=8.5, header=False)
    shp(s, 7.08, 4.82, 4.14, 1.86, fill=LBLUE, line=BLUEB, lw=1.0)
    tb(s, 7.24, 4.90, 3.85, 0.28, '代表取締役社長　守屋 光博 様', size=11, bold=True, color=NAVY)
    tb(s, 7.24, 5.24, 3.85, 1.40, [
        '1991年の創業以来35年にわたり経営を牽引。',
        '採用メッセージでは、SEを「お客様の本当に必要なシステムを企画、立案、構成、設計、製作を出来る人」と定義。'
        '「言われたものを作るのは、本当のSEの仕事ではありません」と、顧客の真の課題に向き合う姿勢を掲げる。',
    ], size=9.5, lsp=1.1)
    confirm_band(s, '創業の経緯と事業の転機となった案件／東京事務所・横浜デザインルームの役割分担と人員配置／'
                    '主要取引先との取引年数')
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 20 事業の強み
    s = S[19]
    clear_body(s)
    set_title_lead(s, '事業の強み（当社理解）',
                   'ハードからWebまでを一社で完結できる技術の幅、社会インフラ・公共分野での実績、ニッチな組込み技術、'
                   'そして35年の安定経営が貴社の特徴と認識。以下は公開情報を基にした当社の整理です。')
    header_bar(s, X0, 1.80, XW, '公開情報から認識している主な強み')
    strengths = [
        ('ハードからWebまで一気通貫',
         '回路設計・基板製造からファームウェア、PC・スマホ・Webアプリ、デザイン、ヘルプデスクまでを社内5部門で完結。'
         '複数領域にまたがる案件を一社で受けられる、受託開発会社として希少な体制。',
         'システム／開発／営業／デザイン／CS'),
        ('社会インフラ・公共分野の実績',
         '公営競技のトータリゼーション、電力・水道・ガスの自動検針、医療機器、防衛装備庁・産総研・九州大学との取引など、'
         '高い信頼性が求められる領域での開発実績。',
         'ミッションクリティカル領域'),
        ('参入障壁の高い組込み技術',
         '遊技機の表示制御（SH・VDP）、スペクトラム拡散・HDLC等の通信制御、FPGAによる画像合成など、'
         '経験者が限られるニッチ領域のノウハウを長年蓄積。',
         '通信制御 × 画像制御'),
        ('上流から担う高付加価値の開発',
         '企画・設計から担う請負（持ち帰り）開発を軸に、売上総利益率は70%台（2024・2025年12月期）。'
         'SEを「お客様に本当に必要なシステムを企画・設計できる人」と定義して育成。',
         '売上総利益率 70.5%（2025年12月期）'),
        ('35年の安定経営と厚い財務',
         '直近6期（2020〜2025年12月期）すべて黒字。純資産195,075千円・自己資本比率75.6%の実質無借金経営。'
         '長年の取引先との継続取引を軸にした顧客基盤と認識。',
         '自己資本比率 75.6%（2025年12月末）'),
        ('一体感のある組織と2拠点体制',
         '毎月の全社ミーティングや社員旅行で一体感を醸成し、新卒採用も継続。'
         '横浜駅・秋葉原の2拠点に加え、プライバシーマーク・労働者派遣事業許可を保有。',
         'Pマーク／派遣許可／首都圏2拠点'),
    ]
    cw, gap = (XW - 0.32) / 3, 0.16
    for i, (ttl, body, tag) in enumerate(strengths):
        x = X0 + (i % 3) * (cw + gap)
        y = 2.20 + (i // 3) * 2.06
        h = 1.96
        shp(s, x, y, cw, h, fill=WHITE, line=BORDER)
        badge(s, x + 0.12, y + 0.12, '%02d' % (i + 1))
        tb(s, x + 0.64, y + 0.10, cw - 0.74, 0.40, ttl, size=11.5, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
        shp(s, x + 0.15, y + 0.57, cw - 0.30, 0.02, fill=BORDER, kind=MSO_SHAPE.RECTANGLE)
        tb(s, x + 0.15, y + 0.67, cw - 0.30, 0.98, body, size=9.5, lsp=1.12)
        tb(s, x + 0.15, y + h - 0.30, cw - 0.30, 0.20, tag, size=8.5, bold=True, color=BLUEB)
    shp(s, X0, 6.38, XW, 0.98, fill=LBLUE, line=BLUEB, lw=1.0)
    shp(s, X0, 6.38, 1.54, 0.98, fill=NAVY)
    shp(s, X0 + 1.34, 6.38, 0.20, 0.98, fill=NAVY, kind=MSO_SHAPE.RECTANGLE)
    tb(s, X0 + 0.08, 6.38, 1.32, 0.98, ['M&Aで評価', 'されやすい点', '（当社見立て）'], size=9.5, bold=True,
       color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, lsp=1.0)
    tb(s, X0 + 1.69, 6.43, XW - 1.85, 0.90, [
        '① 組込み・業務系・Webの技術者を一括で迎え入れられ、買い手の開発キャパシティと対応領域を即座に広げられる',
        '② 上場メーカー・大手SIer系・公共機関との長年の取引口座と実績を引き継げる',
        '③ ネットキャッシュと厚い純資産を伴う健全な財務（譲渡価格の評価にプラスに働く要素）',
    ], size=9.5, bold=False, lsp=1.12, anchor=MSO_ANCHOR.MIDDLE)
    tb(s, X0, 7.40, XW, 0.20, '※上記は公開情報を基にした当社理解です。実際の状況は本日のご面談で伺えれば幸いです。',
       size=8, color=NOTE)
    set_notes(s, SOURCES)

    # ------------------------------------------------------------ 21 本日伺いたい事項
    s = S[20]
    clear_body(s)
    set_title_lead(s, '本日ぜひ伺いたい事項',
                   '本日は、貴社の歩みと事業の実態、今後のお考えを中心に伺えれば幸いです。'
                   '以下はご面談の論点案です（ご回答いただける範囲で結構です）。')
    header_bar(s, X0, 1.80, XW, '本日ぜひ伺いたい事項')
    asks = [
        ('創業35年の歩みと現在の事業', '創業の経緯、事業の転機となった案件、現在の主力事業（業務系／組込み／デザイン）と売上・粗利の構成'),
        ('顧客・取引の状況', '主要顧客の構成と取引年数、元請・二次請の比率、請負／SES／保守の内訳、単価改定（価格転嫁）の状況'),
        ('開発体制・人材', '部門別の人員とスキル構成、キーパーソン、協力会社の活用状況、採用・育成・定着に向けた取り組み'),
        ('今後の事業環境と成長戦略', '生成AIの普及が開発・デザイン需要に与える影響、AI活用の方針、注力したい領域・新規顧客の開拓'),
        ('資産・関係会社', '保有不動産・保険積立金・投資有価証券の内容、関係会社（アンビエンス社等）との関係、各拠点の物件の権利関係'),
        ('今回のご面談の背景とご意向', 'ご検討の背景、承継に関するお考え、譲渡後のご役割や従業員の処遇に関するご希望、時間軸'),
    ]
    cw2 = (XW - 0.18) / 2
    for i, (ttl, body) in enumerate(asks):
        x = X0 + (i % 2) * (cw2 + 0.18)
        y = 2.20 + (i // 2) * 1.40
        shp(s, x, y, cw2, 1.30, fill=WHITE, line=BORDER)
        badge(s, x + 0.14, y + 0.14, '%02d' % (i + 1))
        tb(s, x + 0.70, y + 0.12, cw2 - 0.85, 0.38, ttl, size=12, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
        shp(s, x + 0.70, y + 0.56, cw2 - 0.85, 0.02, fill=BORDER, kind=MSO_SHAPE.RECTANGLE)
        tb(s, x + 0.70, y + 0.66, cw2 - 0.85, 0.60, body, size=9.5, lsp=1.12)
    shp(s, X0, 6.48, XW, 0.54, fill=LBLUE, line=BORDER)
    tb(s, X0 + 0.2, 6.48, XW - 0.4, 0.54,
       '※上記は公開情報を基にした当社理解です。本日のご面談で、実際の事業の特色や今後の方向性を伺えれば幸いです。',
       size=10.5, bold=True, color=TXT, anchor=MSO_ANCHOR.MIDDLE)

    # ------------------------------------------------------------ 23 候補先企業（ノンネーム）
    s = S[22]
    t = [sh for sh in s.shapes if sh.has_table][0].table
    cands = [
        ['A社', '独立系SIer（首都圏、受託開発・SES）', '従業員数\n300～1,000名',
         '神奈川エリアの開発拠点・エンジニアの確保、組込み領域への進出',
         '貴社の業務系・組込み双方の技術者と顧客口座を取り込み、上流工程からの一括受注を拡大。横浜拠点を強化。'],
        ['B社', '組込みソフトウェア・制御システム開発（上場）', '従業員数\n500～1,000名',
         '通信・画像制御の技術者獲得、計測・遊技機分野の顧客拡大',
         '貴社のファームウェア・ハード設計力と同社の開発規模を組み合わせ、量産機器向け開発の受注力を強化。'],
        ['C社', '遊技機・アミューズメント関連の開発会社', '従業員数\n100～300名',
         '演出・表示制御ソフト開発の内製化、開発キャパシティの拡大',
         '貴社の遊技機表示制御の開発実績を取り込み、機種開発のリードタイム短縮と品質向上を実現。'],
        ['D社', 'エネルギー・計量機器関連のIT企業', '従業員数\n100～300名',
         'スマートメーター・検針システムの開発体制強化',
         '貴社の自動検針・メータ制御・ピークカット等の知見を活用し、電力・ガス・水道の検針DX案件に対応。'],
        ['E社', 'IT人材サービス・SES（上場グループ）', '従業員数\n300～1,000名',
         '請負開発機能の獲得、エンジニアの高付加価値化',
         '貴社の持ち帰り開発体制と品質管理（Pマーク）を取り込み、SESから請負への転換と単価向上を推進。'],
        ['F社', 'Web制作・デジタルマーケティング会社', '従業員数\n50～100名',
         'システム開発機能の内製化、EC・Webシステム案件の拡大',
         'システム部・デザイン部の一体体制を活用し、デザインから開発・運用までのワンストップ提案を実現。'],
    ]
    for ri, row in enumerate(cands, start=1):
        for ci, v in enumerate(row):
            set_cell(t.cell(ri, ci), v)

    # ------------------------------------------------------------ 仕上げ
    for sl in prs.slides:      # STOP版のノート（出典URL）を残さない
        if sl.has_notes_slide and 'stop' in sl.notes_slide.notes_text_frame.text.lower():
            set_notes(sl, SOURCES)
    n = prune_rels(prs)
    probs = check_tables(prs)
    prs.save(out)
    scrub_doc_props(out, title='ご面談資料', author='株式会社M&A承継機構')
    print('saved', out, '| pruned rels:', n, '| table problems:', probs or 'なし')


if __name__ == '__main__':
    build(sys.argv[1], sys.argv[2])
