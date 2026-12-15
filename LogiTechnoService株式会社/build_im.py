"""LogiTechnoService株式会社 企業概要書（IM）を当社テンプレートから作る（鳥塚・鶴岡中央青果261027の作り方に準拠）。

- テンプレート：.claude/skills/ma-deal-docs/assets/im_template.pptx（36頁）を複製し、使う頁を残して転用・複製する
- 表はすべて案件マスター（IM→シート）の貼付範囲を paste_range で貼る。リード文・Commentの数字もマスターから読む
- 画像中心の頁（LP型）を5頁入れる：海上コンテナ物流の「場」をつくる会社／事業の全体像／デポ・CRUコンサルティング／
  物流DX／情報発信と業界ネットワーク。写真・図は対象会社の公開サイトから取得（写真/README.md）
- 内部限情報（他社仲介・紹介者・希望手取額・株式買戻しの条件・買手候補の制限・社内メモ）は書かない。
  check_confidential.py に禁止語を渡して検査する
- 人物が識別できる写真（代表者・研究会の集合写真）は載せない。従業員の氏名はイニシャル（名・姓の順。例：田中花子→H.T）で示す（依頼者指示 2026/12/15）。
  伏せるのは従業員の氏名のみで、役員・得意先・協力会社・事例の会社名は記載する

使い方: python build_im.py <案件マスター.xlsx> <出力.pptx>
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SK = '/home/user/github-1st/.claude/skills/ma-deal-docs/scripts'
sys.path.insert(0, SK)
import im_builder as ib  # noqa: E402
from im_paste import (clone, comment, fill_comment, note, paste_range, place, range_height, remove,  # noqa: E402
                      remove_null_pics, remove_watermark, remove_yellow, scrub_doc_props, set_box, set_lead,
                      set_text, shape_by_id)
from openpyxl import load_workbook  # noqa: E402
from PIL import Image  # noqa: E402
from pptx.chart.data import CategoryChartData  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

MASTER, OUT = sys.argv[1], sys.argv[2]
PHOTO = os.path.join(HERE, '写真')
wb = load_workbook(MASTER, data_only=True)
v = lambda sh, a: wb[sh][a].value
K = lambda x: f'{x / 1e3:,.0f}' if x >= 0 else f'△{-x / 1e3:,.0f}'      # 円→千円
M = lambda x: f'{x / 1e6:,.1f}'                                          # 円→百万円
P = lambda x: f'{x * 100:.1f}%'
PH = lambda a: v('PLハイライト', a)
BH = lambda a: v('BSハイライト', a)
SEG = lambda a: v('事業別売上', a)
SV = lambda a: v('サービス指標', a)
TB = lambda a: v('取引先', a)

# 主要な数値（すべてマスターから）
sales = [PH('D4'), PH('E4'), PH('F4')]
gp = [PH('D6'), PH('E6'), PH('F6')]
op = [PH('D8'), PH('E8'), PH('F8')]
ebitda_adj = [PH('D24'), PH('E24'), PH('F24')]
ebitda_w = PH('C27')                    # 直近2期 5:3 加重（評価書と同じ）
nc = BH('C29')                          # ネットキャッシュ（評価書と同額）
n_partner = int(str(SV('C13')).replace('社以上', ''))
n_cust = SV('C12')
n_depot = int(str(SV('C15')).split('拠点')[0])
n_lm = SV('C5')
n_km, n_km_paid = SV('C10'), SV('C11')
lm_fee_now, lm_fee_jan, lm_cut = SV('C6'), SV('C7'), SV('C8')
n_ken = int(str(SV('C14')).split('回')[0])
gm_t2, gm_t3 = SEG('C26'), SEG('C27')
sga = [v('SGA', 'E40'), v('SGA', 'G40'), v('SGA', 'I40')]
nt_gp3 = SEG('H8') + SEG('H9') + SEG('H10')          # 運送以外の売上総利益（第3期）
nt_gp2 = SEG('G8') + SEG('G9')
em_n, em_age, em_n27 = v('従業員', 'E37'), v('従業員', 'E38'), v('従業員', 'E39')
pay27 = K(v('修正PL', 'L65') / 12)            # 2027年1月以降の従業員給与（月額計）
soc = f"{v('修正PL', 'F67') * 100:.0f}%"
assert PH('C28') and PH('C29') and PH('C30'), 'PLハイライトの調整後EBITDAが修正PLと一致しない'
assert BH('C23') == 1 and BH('C24') == 1, 'BSハイライトの合計が決算書と一致しない'

ACC_L = RGBColor(0xBF, 0xE6, 0xF7)        # 紺地の上の淡い水色
SOFT = RGBColor(0xF7, 0xF9, 0xFB)


def T(s, x, y, w, h, text, size, color=ib.BODY, bold=False, align=PP_ALIGN.LEFT, font=ib.JP,
      anchor=MSO_ANCHOR.TOP, line_sp=None):
    return ib.textbox(s, x, y, w, h, text, size=size, bold=bold, color=color, align=align, font=font,
                      anchor=anchor, line_sp=line_sp)


def fit(ref, target, hmax=1.0):
    return min(hmax, target / range_height(wb, ref))


def paste(s, ref, x, y, w, fs, target=None, hmax=1.0):
    hs = fit(ref, target, hmax) if target else hmax
    paste_range(s, wb, ref, x, y, w, hscale=hs, fscale=fs)
    return y + range_height(wb, ref, hscale=hs)


def drop_pics(s):
    for sh in list(s.shapes):
        if sh.shape_type == 13:
            sh._element.getparent().remove(sh._element)


def section(s, text):
    for sh in s.shapes:
        if sh.name == 'タイトル 1' and not sh.is_placeholder:
            set_text(sh, text)


def title(s, text):
    assert ib.set_title(s, text) is not None


def fit_pic(s, path, x, y, w, h):
    """図（説明図・画面）は切らずに枠内へ収める。"""
    iw, ih = Image.open(path).size
    r = min(w / iw, h / ih)
    pw, ph_ = iw * r, ih * r
    return s.shapes.add_picture(path, Inches(x + (w - pw) / 2), Inches(y + (h - ph_) / 2), Inches(pw), Inches(ph_))


def lp_frame(s, ttl, sec):
    """複製した頁を白紙に戻す（タイトル・章名だけ残す）。"""
    for sh in list(s.shapes):
        keep = (sh.is_placeholder and sh.placeholder_format.idx == 0) or sh.name == 'タイトル 1'
        if not keep:
            sh._element.getparent().remove(sh._element)
    title(s, ttl)
    section(s, sec)


def badge(s, x, y, d, text, fill=ib.BLUE, size=12):
    ib.rect(s, x, y, d, d, fill=fill, line=ib.WHITE, lw=1.5, shape=MSO_SHAPE.OVAL)
    T(s, x, y + d / 2 - 0.15, d, 0.30, text, size, ib.WHITE, True, PP_ALIGN.CENTER, font=ib.NUM)


def kpi(s, x, y, w, h, big, unit, label, big_size=30):
    ib.rect(s, x, y, w, h, fill=SOFT, line=ib.GREY)
    ib.rect(s, x, y, w, 0.06, fill=ib.BLUE)
    T(s, x + 0.10, y + 0.12, w / 2 + 0.05, 0.55, big, big_size, ib.NAVY, True, PP_ALIGN.RIGHT, font=ib.NUM)
    T(s, x + w / 2 + 0.20, y + 0.36, w / 2 - 0.25, 0.30, unit, 12, ib.NAVY, True)
    T(s, x + 0.05, y + h - 0.32, w - 0.10, 0.24, label, 8.5, ib.NOTE, False, PP_ALIGN.CENTER)


def meaning_band(s, y, items, head='買手にとっての意味（弊社の評価）', h=1.10):
    ib.rect(s, 0.34, y, 11.01, h, fill=ib.NAVY)
    T(s, 0.55, y + 0.10, 5.0, 0.28, head, 11, ACC_L, True)
    mw = (11.01 - 0.42) / len(items)
    for i, t_ in enumerate(items):
        x = 0.55 + i * mw
        T(s, x, y + 0.40, 0.3, 0.5, '✓', 15, ACC_L, True)
        T(s, x + 0.30, y + 0.44, mw - 0.42, h - 0.50, t_, 10, ib.WHITE, True, line_sp=1.1)


def band(sh, head, body):
    """特徴・強み・成長性の帯（1段落目＝見出し、2段落目＝本文の書式を保つ）。"""
    import copy
    from pptx.oxml.ns import qn
    txb = sh.text_frame._txBody
    ps = txb.findall(qn('a:p'))
    hp, bp = copy.deepcopy(ps[0]), copy.deepcopy(ps[1])
    for p in ps:
        txb.remove(p)
    for tmpl, text in ((hp, head), (bp, body)):
        p = copy.deepcopy(tmpl)
        rs = p.findall(qn('a:r'))
        for r in rs[1:]:
            p.remove(r)
        rs[0].find(qn('a:t')).text = text
        txb.append(p)


def style_chart(ch, size=8.5):
    ch.font.size = Pt(size)
    ch.font.name = ib.JP


# ================================================================ テンプレートから頁構成を作る
prs = ib.open_template()
ib.keep_slides(prs, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20,
                     24, 25, 26, 28, 29, 30, 31, 35, 36])
ib.strip_red_banners(prs)
ib.fix_broken_pictures(prs)
remove_yellow(prs)
remove_null_pics(prs)
remove_watermark(prs)
(S_COVER, S_INTRO, S_TOC, D_ES, S_BASIC, S_PL, S_BS, S_COND, D_BIZ, S_FLOW, S_LP, S_FEAT, S_SEG, S_CUST, S_OUTS,
 D_ORG, S_ORG, S_SH, S_EMP, S_SITE, D_FIN, S_FBS, S_FPL, S_FSGA, D_APP, S_HIST, S_CEO, S_FEE, S_BACK) = list(prs.slides)


def idx(s):
    return [x.slide_id for x in prs.slides].index(s.slide_id)


def dup(src, after):
    return ib.duplicate_slide(prs, idx(src), after=idx(after))


S_HERO = dup(S_LP, S_BASIC)
S_BIZ = dup(S_LP, S_HERO)
S_DEPOT = S_LP
S_DX = dup(S_LP, S_DEPOT)
S_NET = dup(S_LP, S_DX)
S_MONTH = dup(S_SEG, S_OUTS)

# ================================================================ 表紙・はじめに
ib.set_cover_title(S_COVER, '海上コンテナ物流', '関東地区')
for sh in S_INTRO.shapes:
    if sh.has_table and len(sh.table.rows) == 2:
        for c, t in enumerate(['株式会社M&A承継機構', '田垣内　啓介', '080-4737-4326', 'tagaito_keisuke@ma-sg.co.jp']):
            set_text(sh.table.cell(1, c), t, size=10 if '@' in t else None)

# ================================================================ 基本情報
s = S_BASIC
remove(s, 3, 4, 6, 7, 8, 15)
set_lead(s, f'海上コンテナの貨物利用運送を軸に、コンテナデポの開設支援と物流DXシステムを展開する設立4期目の会社。'
            f'2026年6月期の売上高{M(sales[2])}百万円、調整後EBITDA{K(ebitda_adj[2])}千円。')
yb = paste(s, '会社概要!B2:C15', 0.34, 2.06, 6.41, 0.83, target=5.15)
note(s, 0.34, yb + 0.06, 6.41, ['※許認可は登録通知書による。株式譲渡に伴う届出の要否は要確認。'], size=7.5)
POINTS = [
    '≪海上コンテナ物流の「場」をつくるコンサルティング≫',
    '・コンテナデポ・ICDの企画・開設から運営改善まで支援。代表者によれば、同様のサービスを提供する会社は国内でほかに聞かない。',
    '≪協力会社40社以上を束ねる利用運送≫',
    f'・車両を持たないアセットライト型。得意先{n_cust}社（2026年6月期）、利用運送の粗利率は{P(gm_t2)}→{P(gm_t3)}に改善。',
    '≪自社開発の物流DXサービス≫',
    f'・受注管理システム「ロジマネ」は導入{n_lm}社、月額利用料は{K(lm_fee_jan)}千円（2026年1月）→{K(lm_fee_now)}千円（同12月）。',
    '≪物流効率化の需要拡大≫',
    '・2026年4月から一定規模以上の荷主に物流統括管理者（CLO）の選任が義務化され、効率化の提案需要が拡大。',
    '≪確認中の論点≫',
    '・株式の50%を保有する共同創業者の持分整理、システム共同開発先との契約、代表者への依存と引継ぎ体制。',
]
_, body_ = comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 6.95, 1.62, 4.40, yb - 1.62, POINTS, head='本件のポイント')
fill_comment(body_, POINTS, body=9, head=10, after=2)

# ================================================================ LP① 海上コンテナ物流の「場」をつくる会社
s = S_HERO
lp_frame(s, '海上コンテナ物流の「場」をつくる会社', 'エグゼクティブサマリー')
ib.rect(s, 0.34, 0.98, 11.01, 2.58, fill=ib.NAVY)
ib.photo_tile(s, os.path.join(PHOTO, 'hero_ship.jpg'), 6.45, 0.98, 4.90, 2.58, line=None)
ib.rect(s, 0.34, 3.56, 11.01, 0.06, fill=ib.BLUE)
T(s, 0.70, 1.16, 5.5, 0.30, '海上コンテナ物流のプロデューサー', 12.5, ACC_L, True)
T(s, 0.70, 1.50, 5.7, 0.62, '港と内陸を、', 30, ib.WHITE, True)
T(s, 0.70, 2.10, 5.7, 0.62, '企業と企業を、つなぐ。', 30, ib.WHITE, True)
T(s, 0.70, 2.86, 5.6, 0.55, '貨物利用運送 × コンテナデポ・CRUコンサルティング × 物流DX\n'
  '東京港を拠点に、各地の港・内陸デポ・荷主・運送会社を結ぶ', 10, ACC_L, line_sp=1.15)
KPI = [(str(n_partner), '社以上', '協力会社（海上コンテナの実運送）'),
       (str(n_cust), '社', '利用運送の得意先（2026年6月期）'),
       (str(n_depot), '拠点', '提携コンテナデポ（山梨・愛知・千葉・兵庫）'),
       (str(n_lm), '社', '「ロジマネ」導入企業（2026年12月）')]
kw = (11.01 - 0.15 * 3) / 4
for i, (big, unit, lab) in enumerate(KPI):
    kpi(s, 0.34 + i * (kw + 0.15), 3.80, kw, 1.05, big, unit, lab, big_size=32)
# 設立からの歩み
T(s, 0.34, 5.04, 6.5, 0.28, '設立から3年半の歩み', 11, ib.NAVY, True)
MS = [('2023.7', '設立'), ('2023.11', '利用運送の登録\nICD開設を支援'), ('2024.12', '名古屋の新CY\nの運営に協力'),
      ('2025.4', '「ロジマネ」\n提供開始'), ('2026.2', '「海コン\nマッチング」'), ('2026.10', 'マッチング\n有料化'),
      ('2027.1', f'第{n_ken + 1}回\n研究会')]
step = 6.4 / len(MS)
ib.rect(s, 0.34 + step / 2, 5.70, step * (len(MS) - 1), 0.03, fill=ib.PALE)
for i, (d, lab) in enumerate(MS):
    cx = 0.34 + step * (i + 0.5)
    T(s, cx - 0.45, 5.36, 0.9, 0.22, d, 9, ib.NAVY, True, PP_ALIGN.CENTER, font=ib.NUM)
    last = i == len(MS) - 1
    ib.rect(s, cx - 0.11, 5.60, 0.22, 0.22, fill=ib.WHITE if last else ib.BLUE, line=ib.BLUE, lw=1.5,
            shape=MSO_SHAPE.OVAL)
    T(s, cx - 0.48, 5.90, 0.96, 0.45, lab + ('（予定）' if last else ''), 8, ib.BODY, False, PP_ALIGN.CENTER, line_sp=1.05)
# 業績の推移（百万円）
X2 = 7.15
T(s, X2, 5.04, 4.2, 0.28, '業績の推移（百万円）', 11, ib.NAVY, True)
base, hmax, bw = 6.40, 0.78, 0.62
for i, (lab, sv_, ev_) in enumerate(zip(['24年6月期', '25年6月期', '26年6月期'], sales, ebitda_adj)):
    x = X2 + 0.15 + i * 1.40
    h = hmax * sv_ / max(sales)
    ib.rect(s, x, base - h, bw, h, fill=ib.NAVY if i == 2 else RGBColor(0x9D, 0xC3, 0xE6))
    T(s, x - 0.3, base - h - 0.24, bw + 0.6, 0.22, M(sv_), 10, ib.NAVY, True, PP_ALIGN.CENTER, font=ib.NUM)
    T(s, x - 0.3, base + 0.03, bw + 0.6, 0.2, lab, 8, ib.NOTE, False, PP_ALIGN.CENTER)
    T(s, x + bw + 0.02, base - 0.30, 0.75, 0.3, f'EBITDA*\n{M(ev_)}', 7.5, ib.BLUE, True, line_sp=1.0)
ib.rect(s, X2, base, 4.2, 0.012, fill=ib.NOTE)
note(s, 0.34, 6.78, 11.0, [
    '※数値は案件マスター（決算書、利用運送事業 管理表、システム収支管理表、会社HP）。*調整後EBITDA（役員報酬・人件費・スポット売上を調整。'
    '財務ハイライト参照）。写真は対象会社HPより。',
    '※提携デポは会社HPの掲載拠点（山梨県南アルプス市・愛知県弥富市・千葉県袖ケ浦市・兵庫県三木市）。'], size=7.5)

# ================================================================ LP② 事業の全体像（4つの事業）
s = S_BIZ
lp_frame(s, '事業の全体像', 'エグゼクティブサマリー')
T(s, 0.34, 0.98, 11.0, 0.40, '4つの事業で、海上コンテナ物流をワンストップで支える', 18, ib.NAVY, True)
T(s, 0.34, 1.40, 11.0, 0.26, '運送の手配だけでなく、コンテナが集まる「場」の企画と、現場の業務を効率化するシステムまで提供する。'
  'コンサル・システムの顧客が利用運送の協力会社にもなるなど、事業同士で顧客がつながっている。', 10.5, ib.BODY)
CARDS = [
    ('port_trucks.jpg', '貨物利用運送',
     f'売上高 {M(SEG("E7"))}百万円（構成比{P(SEG("F7"))}）',
     f'港・内陸デポ・荷主の間の海上コンテナ輸送を手配。協力会社{n_partner}社以上から地域・特性に合う実運送会社を選び、'
     'シャーシの手配やCRU・中継輸送の組み立てまで行う。'),
    ('yard.jpg', 'デポ・CRUコンサルティング',
     f'売上高 {M(SEG("E8"))}百万円（営業支援を含む）',
     'コンテナデポ・ICDの企画・開設から運営改善まで支援。輸入の空コンテナを輸出に再利用するCRUの提案で、'
     '荷主・運送会社のコスト・CO2・運転時間を減らす。'),
    ('logimane_screen.png', '物流DXシステム',
     f'売上高 {M(SEG("E9"))}百万円（前期{M(SEG("D9"))}百万円）',
     f'海上コンテナの受注管理システム「ロジマネ」（導入{n_lm}社）と、案件と車両をつなぐ「海コンマッチング」を'
     '外部の開発会社と共同開発し、月額課金で提供。'),
    ('warehouse.jpg', '営業支援・業務支援・紹介',
     f'スポット売上 {M(SEG("E10"))}百万円（重機紹介）',
     '人材の確保が難しい運送会社に、顧問契約で営業・業務・損益管理を支援。コンテナ・重機・リーチスタッカー・'
     '土地倉庫等の販売紹介や人材紹介も行う。'),
]
cw_, gap = (11.01 - 0.12 * 3) / 4, 0.12
for i, (ph_, head, sub, body) in enumerate(CARDS):
    x = 0.34 + i * (cw_ + gap)
    ib.rect(s, x, 1.80, cw_, 4.02, fill=ib.WHITE, line=ib.GREY)
    if ph_.endswith('.png'):
        ib.rect(s, x, 1.80, cw_, 1.78, fill=RGBColor(0xEE, 0xF5, 0xFB))
        fit_pic(s, os.path.join(PHOTO, ph_), x + 0.12, 1.86, cw_ - 0.24, 1.66)
    else:
        ib.photo_tile(s, os.path.join(PHOTO, ph_), x, 1.80, cw_, 1.78, line=None)
    badge(s, x + 0.14, 3.33, 0.50, f'{i + 1:02d}', size=13)
    T(s, x + 0.14, 3.92, cw_ - 0.28, 0.30, head, 12, ib.NAVY, True)
    T(s, x + 0.14, 4.24, cw_ - 0.28, 0.24, sub, 9, ib.BLUE, True)
    ib.textbox(s, x + 0.14, 4.54, cw_ - 0.28, 1.22, body, size=9, color=ib.BODY, line_sp=1.15)
meaning_band(s, 5.98, [f'海上コンテナの実運送網（協力会社{n_partner}社以上）と得意先{n_cust}社を一度に獲得できる',
                       'デポ開設・CRUの企画力で、荷主・港運会社への提案の幅が広がる',
                       '自社開発のDXツールで、運送会社の業務効率化と継続課金の収入源を得られる'])
note(s, 0.34, 7.18, 11.0, ['※売上高は2026年6月期（会計ベース、事業別売上高参照）。写真・図は対象会社HP・サービスサイトより。'
                           '「買手にとっての意味」は弊社の評価。'], size=7.5)

# ================================================================ 財務ハイライト（P/L）
s = S_PL
drop_pics(s)
set_lead(s, f'売上高は{M(sales[0])}→{M(sales[1])}→{M(sales[2])}百万円。2026年6月期は粗利率{P(gp[2] / sales[2])}に改善し、'
            f'調整後EBITDAは{K(ebitda_adj[2])}千円（直近2期の5:3加重で{K(ebitda_w)}千円）。')
yb = paste(s, 'PLハイライト!B2:F24', 0.34, 1.6, 6.62, 0.875, target=4.95)
note(s, 0.34, yb + 0.10, 6.62, [
    '※EBITDA＝営業利益＋減価償却費（第1期は繰延資産償却を含む）。第1期（2023年7月設立）は立上げ期で、利用運送の本格稼働は2023年10月以降。',
    f'※第1期の2024年4月は単月の売上高が{K(v("月別売上", "L6"))}千円と突出（内容は要確認）。'], size=7.5)
place(shape_by_id(s, 8), 7.06, 1.6, 4.29, 3.95)
place(shape_by_id(s, 9), 7.06, 2.16, 4.28, 3.3)
place(shape_by_id(s, 2), 7.06, 5.65, 4.29, 1.95)
place(shape_by_id(s, 10), 7.07, 5.70, 4.28, 1.85)
cust_k = [TB('G5'), TB('I5')]
fus = [TB('G9'), TB('I9')]
fill_comment(shape_by_id(s, 9), [
    '≪売上高≫',
    f'・第2期は大口得意先の取扱拡大で{K(sales[1])}千円。第3期は大口2社の取扱減（{K(cust_k[0] + fus[0])}→{K(cust_k[1] + fus[1])}千円）で'
    f'利用運送が減ったが、コンサル・システムが伸び{K(sales[2])}千円。',
    '≪売上総利益≫',
    f'・粗利率は{P(gp[0] / sales[0])}→{P(gp[1] / sales[1])}→{P(gp[2] / sales[2])}。第3期は利用運送の粗利率改善'
    f'（{P(gm_t2)}→{P(gm_t3)}）と運送以外の売上が寄与。',
    '≪営業利益≫',
    f'・販管費は{K(sga[0])}→{K(sga[1])}→{K(sga[2])}千円。第3期は役員報酬（2名）・人件費・支払手数料が増加。',
    '≪営業外損益≫',
    f'・第3期は為替差益{K(v("PL", "I23"))}千円（FX取引、事業外）と支払手数料{K(v("PL", "I30"))}千円（内容は要確認）。',
], body=8.5, head=9.5, after=2)
fill_comment(shape_by_id(s, 10), [
    '【調整項目】',
    '≪役員報酬・給料・社会保険料≫',
    f'・2026年9月に退任した代表取締役の報酬（第3期{K(PH("F18"))}千円）を加算し、給料は2027年1月以降の従業員体制（{em_n27}名・月額計{pay27}千円）に置換。社保は{soc}で連動',
    '≪貸倒引当金繰入額・スポット売上≫',
    f'・貸倒実績がないため繰入額を加算。第3期の重機紹介支援（{K(-PH("F22"))}千円）は非経常として控除',
    f'✓ 調整後EBITDA {K(ebitda_adj[2])}千円（2026年6月期）',
], body=8, head=9, after=1)

# ================================================================ 財務ハイライト（B/S）
s = S_BS
drop_pics(s)
set_lead(s, f'総資産{M(BH("C21"))}百万円、自己資本比率{P(BH("C27"))}。現預金{M(BH("C5"))}百万円に対し金融機関借入は'
            f'{M(BH("F12"))}百万円で、ネットキャッシュは{M(nc)}百万円（役員借入金・未払法人税等を控除後）。')
yb = paste(s, 'BSハイライト!B2:F21', 0.37, 1.6, 5.47, 0.875, target=5.0)
note(s, 0.37, yb + 0.15, 5.47, ['※2026年6月期末（評価基準日）。2期比較は「財務情報詳細｜貸借対照表」に記載。'], size=7.5)
place(shape_by_id(s, 2), 6.08, 1.6, 5.24, 3.75)
place(shape_by_id(s, 7), 6.08, 2.16, 5.24, 3.1)
place(shape_by_id(s, 6), 6.08, 5.48, 5.24, 2.12)
place(shape_by_id(s, 8), 6.08, 5.55, 5.24, 2.0)
fill_comment(shape_by_id(s, 7), [
    '≪現金及び預金・売掛金≫',
    f'・現預金は前期末比{K(BH("C33"))}千円増加。売掛金{K(BH("C6"))}千円（回転日数{BH("C31"):.0f}日）。',
    '≪固定資産≫',
    '・車両運搬具（営業車両）とソフトウェア。倉庫・トラック等の大型資産は持たない。預託金はFX取引の証拠金。',
    '≪負債≫',
    f'・買掛金{K(BH("F5"))}千円は協力会社への外注費（支払は翌々月末）。'
    f'長期借入金は日本政策金融公庫{K(BH("C36"))}千円・山梨中央銀行{K(BH("C37"))}千円、役員借入金{K(BH("F13"))}千円。',
], body=9, head=10, after=3)
fill_comment(shape_by_id(s, 8), [               # 時価純資産は評価書で扱い、概要書には書かない（依頼者方針 2026/11）
    '【財務の着眼点】',
    '≪運転資本≫',
    f'・協力会社への支払（翌々月末）が回収より遅く、期末は買掛金{K(BH("F5"))}千円＞売掛金{K(BH("C6"))}千円。成長局面でも資金負担が小さい',
    '≪事業外の資産・引当≫',
    f'・FX取引の証拠金{K(BH("C14"))}千円（譲渡前の解消は要確認）。退職金・賞与の引当なし（規程の有無は要確認）',
    f'✓ ネットキャッシュ {K(nc)}千円（現預金・証拠金 − 借入金・役員借入金・未払法人税等）',
], body=9, head=10, after=2)

# ================================================================ 譲渡希望条件
s = S_COND
set_text(shape_by_id(s, 19), '株式100％譲渡')
set_text(shape_by_id(s, 56), '別途ご案内（売主様と協議中）')
set_text(shape_by_id(s, 256), ['代表者は譲渡後も経営に参画（期間・役職は協議）',
                               '従業員の継続雇用、代表者保証の解除（保証の有無は要確認）',
                               '役員借入金は譲渡時に精算'], size=13)
set_text(shape_by_id(s, 264), ['資本力のある企業との連携による事業拡大',
                               '（コンサルティング・システム事業の展開を加速したい）'], size=14)

# ================================================================ 事業内容（商流）
s = S_FLOW
set_lead(s, f'フォワーダー等から受けた海上コンテナ輸送を協力会社{n_partner}社以上に手配する利用運送が売上の9割超。'
            'デポ開設支援のコンサルと自社開発システムが、運送会社・港運会社との関係を深める。')
set_text(shape_by_id(s, 5), '外注先・提携先')
set_text(shape_by_id(s, 8), [f'協力会社 {n_partner}社以上（実運送）', 'シャーシのリース・賃借',
                             f'提携デポ {n_depot}拠点（山梨・愛知・千葉・兵庫）'], size=9.5)
set_text(shape_by_id(s, 17), '主要販売先')
set_text(shape_by_id(s, 13), ['㈱近鉄エクスプレス', 'センコーインターナショナル㈱', '㈱エスワイプロモーション',
                              f'ほか 計{n_cust}社（利用運送）', '運送会社・港運会社（コンサル・システム）'], size=9)
set_text(shape_by_id(s, 21), 'LogiTechnoService株式会社')
set_text(shape_by_id(s, 39), '貨物利用運送事業')
set_text(shape_by_id(s, 51), ['海上コンテナ輸送の手配', f'売上高 {M(SEG("E7"))}百万円'])
set_text(shape_by_id(s, 52), ['港⇔デポ⇔荷主', 'シャーシプール賃貸', 'CRU・中継輸送の手配'])
set_text(shape_by_id(s, 46), '物流コンサルティング事業')
set_text(shape_by_id(s, 49), ['デポ・ICDの開設支援', 'CRUの企画提案'])
set_text(shape_by_id(s, 50), ['営業・業務支援（顧問）', '重機・設備の販売紹介'])
set_text(shape_by_id(s, 47), '物流システム事業')
set_text(shape_by_id(s, 55), ['「ロジマネ」受注管理', f'（導入{n_lm}社）'])
set_text(shape_by_id(s, 56), ['「海コンマッチング」', f'（登録{n_km}アカウント）'])
set_text(shape_by_id(s, 12), 'システム共同開発先')
set_text(shape_by_id(s, 25), ['外部の開発会社', '（開発・保守）'])
set_text(shape_by_id(s, 26), ['収益を配分', '契約内容は要確認'])

# ================================================================ LP③ コンテナデポ・CRUコンサルティング
s = S_DEPOT
lp_frame(s, 'コンテナデポ・CRUコンサルティング', '事業概要')
T(s, 0.34, 0.98, 11.0, 0.40, 'コンテナが滞らない「場」を、企画から開設・運営まで', 18, ib.NAVY, True)
T(s, 0.34, 1.40, 11.0, 0.42, '港湾の混雑・空コンテナの回送・ドライバー不足という海上コンテナ物流の課題に、内陸のコンテナデポ（ICD）と'
  'CRUの仕組みで応える。代表者によれば、デポの企画・開設を支援する会社は国内でほかに聞かない。', 10, ib.BODY, line_sp=1.1)
for x, ph_, cap in ((0.34, 'depot_map.png', f'提携デポ{n_depot}拠点（会社HPより）'),
                    (5.95, 'icd_flow.png', 'ICD中継ターミナルの仕組み（会社HPより）')):
    ib.rect(s, x, 1.92, 5.40, 2.62, fill=RGBColor(0xEE, 0xF5, 0xFB))
    fit_pic(s, os.path.join(PHOTO, ph_), x + 0.08, 1.98, 5.24, 2.50)
    T(s, x, 4.57, 5.4, 0.2, cap, 8, ib.NOTE)
CASES = [
    ('ICD中継ターミナルの開設', '山梨県南アルプス市｜2023年11月開業',
     '内陸のICDを併設した中継ターミナルをプロデュース。京浜港⇔同市の輸入・輸出各1本をCRU1本にすると、'
     'CO2を年75.6t（40.7%）、運転時間を年2,640時間（50%）削減できる（同施設の試算）。'),
    ('名古屋エリアの新コンテナヤード', '川越運送㈱（三重県）｜2025年春開設',
     '運送会社が開設するコンテナヤードのデポ運営に協力。シャーシの回転率向上と運行コストの削減を狙う取組として'
     '業界紙（海事プレス、2024年12月）に掲載。'),
    ('運送会社の経営改善', '丸田運輸倉庫㈱（大東港運グループ）｜2024年4〜9月',
     '運行・収支の分析と改善策の提案を受託。デポ開設後の運営や、協力会社・システム導入先としての取引につながる'
     '（協力会社の最大手はコンサル・ロジマネの顧客でもある）。'),
]
cw3 = (11.01 - 0.15 * 2) / 3
for i, (head, sub, body) in enumerate(CASES):
    x = 0.34 + i * (cw3 + 0.15)
    ib.rect(s, x, 4.86, cw3, 1.92, fill=ib.WHITE, line=ib.GREY)
    ib.rect(s, x, 4.86, 0.06, 1.92, fill=ib.BLUE)
    T(s, x + 0.18, 4.94, 1.2, 0.2, f'CASE {i + 1}', 9, ib.BLUE, True, font=ib.NUM)
    T(s, x + 0.18, 5.14, cw3 - 0.3, 0.28, head, 11.5, ib.NAVY, True)
    T(s, x + 0.18, 5.42, cw3 - 0.3, 0.22, sub, 8.5, ib.NOTE)
    ib.textbox(s, x + 0.18, 5.68, cw3 - 0.32, 1.05, body, size=8.8, color=ib.BODY, line_sp=1.12)
note(s, 0.34, 6.88, 11.0, [
    f'※コンサルティング売上は{M(SEG("C8"))}→{M(SEG("D8"))}→{M(SEG("E8"))}百万円（営業支援・業務支援の顧問料を含む）。対応は代表者のみ（代表者の経歴と引継ぎを参照）。',
    '※出所：ICD中継ターミナル資料（2023年）、海事プレス（2024年12月24日付）、コンサルティング報告書。顧客の財務情報は記載しない。'], size=7.5)

# ================================================================ LP④ 物流DX
s = S_DX
lp_frame(s, '物流DX｜ロジマネ・海コンマッチング', '事業概要')
T(s, 0.34, 0.98, 11.0, 0.40, '中小運送会社のアナログ業務を、自社開発のシステムで変える', 18, ib.NAVY, True)
T(s, 0.34, 1.40, 11.0, 0.26, '現場を知る当社が企画し、外部の開発会社と共同開発。導入後は月額課金で継続収入になる。', 10.5, ib.BODY)
XL, XR, CW2 = 0.34, 5.95, 5.40
for x, name, sub in ((XL, 'ロジマネ', '受注管理システム（2025年4月提供開始）'),
                     (XR, '海コンマッチング', 'マッチングサービス（2026年2月リリース）')):
    ib.rect(s, x, 1.80, CW2, 0.42, fill=ib.NAVY)
    T(s, x + 0.15, 1.85, 2.2, 0.32, name, 14, ib.WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
    T(s, x + 2.0, 1.90, CW2 - 2.1, 0.26, sub, 9, ACC_L, False, PP_ALIGN.RIGHT)
for x in (XL, XR):
    ib.rect(s, x, 2.22, CW2, 1.95, fill=RGBColor(0xEE, 0xF5, 0xFB))
fit_pic(s, os.path.join(PHOTO, 'logimane_screen.png'), XL + 0.08, 2.28, 3.15, 1.83)       # 配車カレンダー画面
fit_pic(s, os.path.join(PHOTO, 'logimane_62.png'), XL + 3.30, 2.32, CW2 - 3.40, 1.75)     # 導入効果（サイト掲載図）
fit_pic(s, os.path.join(PHOTO, 'kaikon_ui.png'), XR + 0.1, 2.26, CW2 - 0.2, 1.87)
kw2 = (CW2 - 0.12 * 2) / 3
for i, (big, unit, lab) in enumerate([(str(n_lm), '社', '導入企業（2026年12月）'),
                                      (f'{lm_cut * 100:.0f}', '%', '受注管理の工数削減'),
                                      (K(lm_fee_now), '千円', '月額利用料（2026年12月）')]):
    kpi(s, XL + i * (kw2 + 0.12), 4.30, kw2, 1.00, big, unit, lab, big_size=26)
for i, (big, unit, lab) in enumerate([(str(n_km), '件', '登録数（2026年7月）'),
                                      (str(n_km_paid), '件', '有料登録数（2026年10月）'),
                                      ('6', 'か月', '登録後の無料期間')]):
    kpi(s, XR + i * (kw2 + 0.12), 4.30, kw2, 1.00, big, unit, lab, big_size=26)
ib.textbox(s, XL, 5.40, CW2, 0.85,
           f'受注・配車・請求を一元管理し、受注管理の工数を21.7時間→8.3時間に削減（当社調べ）。料金は月額{K(SV("C9"))}千円'
           f'（2アカウント）から＋初期費用。月額利用料は2026年1月の{K(lm_fee_jan)}千円から{K(lm_fee_now)}千円に増加。',
           size=9, color=ib.BODY, line_sp=1.15)
ib.textbox(s, XR, 5.40, CW2, 0.85,
           '荷主・フォワーダーの輸送案件と、運送会社の空き車両・帰り便をつなぐ。コンテナサイズ・返却港・シャーシ指定で検索できる。'
           '登録アカウント数は2026年3月の55件から増加し、2026年10月に有料課金（月額6千円／件）を開始。',
           size=9, color=ib.BODY, line_sp=1.15)
ib.rect(s, 0.34, 6.32, 11.01, 0.56, fill=SOFT, line=ib.GREY)
T(s, 0.50, 6.38, 10.7, 0.44,
  f'システム事業の売上高：{M(SEG("D9"))}百万円（2025年6月期）→ {M(SEG("E9"))}百万円（2026年6月期）。'
  f'第4期の2026年7〜12月の請求額は{M(SEG("C23"))}百万円（導入費を含む、システム収支管理表）。',
  10, ib.NAVY, True, anchor=MSO_ANCHOR.MIDDLE)
note(s, 0.34, 6.96, 11.0, [
    '※画面・図はサービスサイトより。工数削減は同サイトの当社調べ。導入社数・利用料・アカウント数はシステム収支管理表。',
    '※共同開発先との契約（知的財産権の帰属・収益配分・支配権変更時の取扱い）は要確認。'], size=7.5)

# ================================================================ LP⑤ 情報発信と業界ネットワーク
s = S_NET
lp_frame(s, '情報発信と業界ネットワーク', '事業概要')
T(s, 0.34, 0.98, 11.0, 0.40, '「繋ぐ」をテーマに、物流業界の学びと出会いの場をつくる', 18, ib.NAVY, True)
T(s, 0.34, 1.40, 11.0, 0.26, f'自社主催の「物流研究会」を{n_ken}回開催し、業界紙への掲載やセミナー登壇も重ねる。'
  '荷主・運送会社・港運会社との接点が、コンサル・システムの営業の入口になっている。', 10.5, ib.BODY)
# 左：物流研究会
ib.rect(s, 0.34, 1.82, 5.40, 0.40, fill=ib.NAVY)
T(s, 0.50, 1.86, 5.0, 0.32, '物流研究会（自社主催）', 13, ib.WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
KEN = [(f'{n_ken - 1:02d}', '2026年7月', '第8回 物流研究会', '物流業界のニュースサイト（LNEWS・LOGISTICS TODAY）に掲載'),
       (f'{n_ken:02d}', '2026年9月', '第9回 物流研究会', '大学生と物流の課題をディスカッション。海事プレスに掲載、YouTubeで公開'),
       (f'{n_ken + 1:02d}', '2027年1月28日', '第10回 物流研究会（予定）', '会社HP・公式LINEで告知')]
for i, (no, d, head, body) in enumerate(KEN):
    y = 2.34 + i * 1.02
    ib.rect(s, 0.34, y, 5.40, 0.92, fill=ib.WHITE, line=ib.GREY)
    badge(s, 0.48, y + 0.17, 0.58, no, fill=ib.BLUE if i < 2 else ib.NOTE, size=14)
    T(s, 1.22, y + 0.08, 2.5, 0.22, d, 9, ib.BLUE, True)
    T(s, 1.22, y + 0.30, 4.4, 0.26, head, 11, ib.NAVY, True)
    T(s, 1.22, y + 0.58, 4.4, 0.30, body, 8.8, ib.BODY)
# 右：メディア・登壇・発信チャネル
ib.rect(s, 5.95, 1.82, 5.40, 0.40, fill=ib.NAVY)
T(s, 6.11, 1.86, 5.0, 0.32, 'メディア掲載・登壇・発信', 13, ib.WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
MEDIA = [('2024年4月', '海事新聞', '千葉県袖ケ浦市のコンテナデポ（内容は要確認）'),
         ('2024年12月', '海事プレス', '名古屋エリアの新コンテナヤードの運営協力'),
         ('2025年5月', '海事プレス', '受注管理システム「ロジマネ」の提供開始'),
         ('2026年10月', '海事プレス', '第9回 物流研究会'),
         ('2026年11月', 'LNEWS seminar', '代表者が登壇（動画を公開）')]
for i, (d, med, body) in enumerate(MEDIA):
    y = 2.34 + i * 0.44
    ib.rect(s, 5.95, y, 5.40, 0.38, fill=SOFT if i % 2 == 0 else ib.WHITE, line=ib.GREY)
    T(s, 6.05, y + 0.08, 1.05, 0.22, d, 8.5, ib.NAVY, True)
    T(s, 7.12, y + 0.08, 1.35, 0.22, med, 8.5, ib.BLUE, True)
    T(s, 8.45, y + 0.08, 2.85, 0.22, body, 8.5, ib.BODY)
CH = [('YouTube', '研究会・セミナーの動画'), ('公式LINE', '研究会の案内・業界情報'), ('会社HP', 'ニュースを随時更新')]
chw = (5.40 - 0.10 * 2) / 3
for i, (nm, d) in enumerate(CH):
    x = 5.95 + i * (chw + 0.10)
    ib.rect(s, x, 4.62, chw, 0.78, fill=ib.PALE, line=None)
    T(s, x, 4.70, chw, 0.28, nm, 11, ib.NAVY, True, PP_ALIGN.CENTER)
    T(s, x, 5.02, chw, 0.30, d, 8.5, ib.BODY, False, PP_ALIGN.CENTER)
meaning_band(s, 5.66, ['荷主・運送会社・港運会社とのネットワークが、新規案件の入口になる',
                       '業界紙への継続的な掲載で、中小の物流会社としては認知度が高い',
                       'CLO義務化で物流効率化に関心を持つ荷主へ、研究会を通じて接点を持てる'], h=1.06)
note(s, 0.34, 6.84, 11.0, ['※出所：会社HPのニュース、海事プレス（2024年12月24日付・2025年5月22日付ほか）、売主様資料。研究会の第1〜7回の開催時期は要確認。'
                           '研究会の写真は参加者が識別できるため掲載しない。「買手にとっての意味」は弊社の評価。'], size=7.5)

# ================================================================ 特徴、強み、成長性等
s = S_FEAT
band(shape_by_id(s, 14), '海上コンテナに特化し、運送・デポ・システムを一体で提案できる',
     '海上コンテナの利用運送を主力に、コンテナデポ・ICDの企画・開設支援、CRUの提案、受注管理システムまでを一社で提供する。'
     '運送の手配だけの会社と違い、荷主・運送会社の物流そのものを組み立て直す提案ができる。')
band(shape_by_id(s, 20), '代表者のデポ開設の経験と、協力会社40社以上のネットワーク',
     f'代表者は物流企業でコンテナ事業部を統括し、デポ・営業所の開設を手がけてきた。協力会社40社以上と得意先{n_cust}社のネットワーク、'
     '物流研究会・業界紙を通じた発信が、新規案件と協力会社の確保を支える。')
band(shape_by_id(s, 29), 'CLO義務化と2024年問題で高まる効率化の需要',
     '2026年4月から一定規模以上の荷主にCLOの選任が義務化され、ドライバーの時間外労働規制（2024年問題）と合わせて'
     'CRU・中継輸送・デポ活用の需要が高まる。対応できる人員が代表者のみのため、買手の人員・営業網と組めば受注を増やせる（弊社の評価）。')

# ================================================================ 事業別売上高
s = S_SEG
drop_pics(s)
title(s, '事業別売上高')
gp_share3 = nt_gp3 / gp[2]
set_lead(s, f'売上の{P(SEG("F7"))}は貨物利用運送。一方、売上総利益ではコンサル・システム・スポットが2026年6月期に'
            f'{P(gp_share3)}を占め、運送以外の事業が収益性を押し上げている。')
yb = paste(s, '事業別売上!B4:J11', 0.34, 1.55, 11.0, 0.78, target=2.5)
note(s, 0.34, yb + 0.06, 11.0, ['※会計ソフトの月次推移損益計算書による。第1期は売上高を1科目で計上しているため、コンサル実績を控除して区分（推計）。'
                                '貨物利用運送の原価は協力会社への外注費とシャーシ賃借料、システムの原価は共同開発先への支払。'], size=7.5)
y0 = yb + 0.50
cd = CategoryChartData()
cd.categories = ['25年6月期', '26年6月期']
for nm, a, b in (('貨物利用運送', 'G7', 'H7'), ('コンサル', 'G8', 'H8'), ('システム', 'G9', 'H9'), ('その他（スポット）', 'G10', 'H10')):
    va, vb = SEG(a), SEG(b)
    cd.add_series(nm, [round(x / 1e6, 1) if isinstance(x, (int, float)) and x else None for x in (va, vb)])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, Inches(0.34), Inches(y0), Inches(5.6), Inches(7.15 - y0), cd)
ch = gf.chart
style_chart(ch)
ch.has_title = True
ch.chart_title.text_frame.text = '事業別の売上総利益（百万円）'
for p in ch.chart_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.size = Pt(10); r.font.bold = True; r.font.name = ib.JP
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(8.5)
plot = ch.plots[0]
plot.gap_width = 60
plot.has_data_labels = True
plot.data_labels.font.size = Pt(8); plot.data_labels.number_format = '0.0'; plot.data_labels.number_format_is_linked = False
for i, col in enumerate(['0B3041', '0889C9', '9DC3E6', 'BFBFBF']):
    ser = plot.series[i]
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = RGBColor.from_string(col)
dl0 = plot.series[0].data_labels
dl0.show_value = True; dl0.number_format = '0.0'; dl0.number_format_is_linked = False
dl0.font.size = Pt(8); dl0.font.color.rgb = ib.WHITE
ch.category_axis.reverse_order = True
ch.value_axis.has_major_gridlines = False
ch.value_axis.visible = False
comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 6.15, y0, 5.2, 7.15 - y0, [
    '≪貨物利用運送≫',
    f'・粗利率は{P(gm_t2)}→{P(gm_t3)}。協力会社の選定と運賃の見直しによる改善と推察（要因は要確認）。',
    '≪コンサル・システム≫',
    f'・原価がほぼかからず、2事業の売上総利益は{K(SEG("G8") + SEG("G9"))}→{K(SEG("H8") + SEG("H9"))}千円。'
    f'システムは第4期の2026年7〜12月に{K(SEG("C23"))}千円を請求済み・予定。',
    '≪その他（スポット）≫',
    f'・2025年7月の重機紹介支援1件（{K(SEG("E10"))}千円）。評価上は非経常として控除。',
], head='Comment', body_dy=0.55)

# ================================================================ 主要得意先（利用運送）
# 得意先・協力会社の社名は開示する（依頼者判断 2026/12/15。売主は取引先への打診を不可としているため、配布先の選定で対応）
s = S_CUST
drop_pics(s)
title(s, '主要得意先（利用運送事業）')
set_lead(s, f'利用運送の得意先は2026年6月期に{n_cust}社。上位はフォワーダー・国際物流会社で、最大の㈱近鉄エクスプレスが'
            f'{P(TB("J5"))}、上位3社で{P(TB("G19"))}。同期からセンコーインターナショナル㈱との取引が拡大。')
yb = paste(s, '取引先!B2:M16', 0.34, 1.55, 11.0, 0.72, target=3.55)
note(s, 0.34, yb + 0.10, 11.0, [
    '※利用運送事業 管理表（得意先別の月次売上）。合計は管理表の合計で、決算書の売上高とは一致しない（計上時期の差等と推察）。鴻池運輸㈱は2部署の合計。',
    f'※得意先数は{TB("G20")}社（2025年6月期）→{TB("I20")}社（2026年6月期）。業種等は公開情報からの推察を含む。'],
    size=7.5)
comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 0.34, yb + 0.55, 11.0, 7.18 - yb - 0.55, [
    '≪得意先の構成≫',
    f'・フォワーダー・国際物流会社・港湾運送会社が中心。上位10社で{P(TB("G21"))}、残り{n_cust - 10}社で{P(TB("J15"))}。',
    '≪取引の継続性≫',
    f'・2026年6月期の上位10社のうち{TB("G22")}社は前期から取引がある。最大得意先の構成比は{P(TB("H5"))}→{P(TB("J5"))}→'
    f'{P(TB("L5"))}（2026年7〜8月）と下がり、分散が進んでいる。得意先との基本契約書の有無・取引条件は要確認。',
], head='Comment', body_dy=0.55)

# ================================================================ 主要協力会社（外注先）
s = S_OUTS
drop_pics(s)
title(s, '主要協力会社（外注先）')
set_lead(s, f'実運送は協力会社{n_partner}社以上に委託。期末の買掛金残高では㈱日の出運輸東日本が{P(v("外注先", "J5"))}で最大'
            '（同社は当社のコンサル・システムの顧客でもある）。')
yb = paste(s, '外注先!B2:M16', 0.34, 1.55, 11.0, 0.8, target=2.6)
note(s, 0.34, yb + 0.10, 11.0, [
    '※勘定科目内訳書（買掛金）の期末残高。協力会社別の年間外注費は総勘定元帳で確認予定。',
    f'※利用運送の外注費は{K(v("外注先", "G19"))}千円（2025年6月期）→{K(v("外注先", "I19"))}千円（2026年6月期）。'],
    size=7.5)
comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 0.34, yb + 0.75, 11.0, 1.75, [
    '≪協力会社との契約≫',
    '・受領済みの物流委託基本契約（2023年12月締結）は、支払が翌々月末、1年ごとの自動更新で、支配権の変更に関する条項はない（権利義務の譲渡は禁止）。'
    '他の協力会社との契約の有無は要確認。',
    '≪支払条件と運転資金≫',
    '・協力会社への支払（翌々月末）が得意先からの回収より遅く、期末は買掛金が売掛金を上回る。成長局面では運転資金を生みやすい構造。',
], head='Comment', body_dy=0.55)

# ================================================================ 月別売上高
s = S_MONTH
drop_pics(s)
title(s, '月別売上高')
mx = v('月別売上', 'C14')
set_lead(s, f'第2期以降は月22〜34百万円で推移し、大きな季節変動はない（2026年6月期の最大月／最小月は{mx:.2f}倍）。'
            f'第4期の利用運送（7〜8月）は前年同期比{P(v("月別売上", "C15"))}増。')
yb = paste(s, '月別売上!B4:O10', 0.34, 1.55, 11.0, 0.72, target=1.8)
note(s, 0.34, yb + 0.06, 11.0, ['※全社は会計ソフトの月次推移損益計算書（合計は決算書と一致）。利用運送は管理表の月次合計で、第4期は7〜8月のみ受領。'
                                '第1期の2024年4月はスポット的な計上を含む可能性（要確認）。'], size=7.5)
y0 = yb + 0.42
cd = CategoryChartData()
cd.categories = ['7月', '8月', '9月', '10月', '11月', '12月', '1月', '2月', '3月', '4月', '5月', '6月']
for r, nm in ((7, '25年6月期（全社）'), (8, '26年6月期（全社）'), (10, '27年6月期（利用運送）')):
    vals = [v('月別売上', f'{c}{r}') for c in 'CDEFGHIJKLMN']
    cd.add_series(nm, [round(x / 1e6, 1) if isinstance(x, (int, float)) else None for x in vals])
gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.34), Inches(y0), Inches(7.0), Inches(7.15 - y0), cd)
ch = gf.chart
style_chart(ch)
ch.has_title = True
ch.chart_title.text_frame.text = '月別売上高の推移（百万円）'
for p in ch.chart_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.size = Pt(10); r.font.bold = True; r.font.name = ib.JP
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(8.5)
ch.value_axis.minimum_scale = 0
ch.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xE9)
ch.value_axis.tick_labels.font.size = Pt(8)
ch.category_axis.tick_labels.font.size = Pt(8)
for i, col in enumerate(['9DC3E6', '0B3041', '0889C9']):
    ser = ch.plots[0].series[i]
    ser.format.line.color.rgb = RGBColor.from_string(col)
    ser.format.line.width = Pt(2)
    ser.smooth = False
    ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = RGBColor.from_string(col)
    ser.marker.format.line.color.rgb = RGBColor.from_string(col)
comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 7.55, y0, 3.8, 7.15 - y0, [
    '≪季節性≫',
    f'・月平均{M(v("月別売上", "C13"))}百万円（2026年6月期）。月ごとの変動は小さく、同期は3〜4月がやや高い。',
    '≪進行期≫',
    f'・利用運送の7〜8月は{M(v("事業別売上", "C18"))}百万円（前年同期{M(v("事業別売上", "C19"))}百万円）。'
    '2026年7月以降の試算表は要確認。',
], head='Comment', body_dy=0.55)

# ================================================================ 組織図
s = S_ORG
src_rep, src_dep, src_mem = shape_by_id(s, 30), shape_by_id(s, 31), shape_by_id(s, 32)
set_lead(s, f'代表者と従業員{em_n}名の少数体制。利用運送の受発注・配車手配は従業員、コンサルティングとシステムの企画は代表者が担う。'
            f'2027年1月以降は従業員{em_n27}名の体制となる。')
set_box(shape_by_id(s, 82), ['【人員構成】', '　役員　：1名', f'　正社員：{em_n}名', f'　合計　：{em_n + 1}名',
                             '　（2026年12月1日時点）'])
place(shape_by_id(s, 82), 0.44, 1.62, 1.95, 1.30)
rep = clone(src_rep, s, 4.97, 1.75, 1.75, 0.70)
set_box(rep, ['清島　陽介', '代表取締役'])
EI = {r: v('従業員', f'D{r}') for r in (5, 6, 7)}         # 従業員のイニシャル（5：利用運送・退職予定、6：システム、7：利用運送）
jd7 = v('従業員', 'I7')
DEPTS = [('利用運送事業', f'正社員 2名', [(f'受発注・配車手配　{EI[7]}', f'{jd7.year}年{jd7.month}月入社'),
                                         (f'受発注・配車手配　{EI[5]}', v('従業員', 'Q5'))]),
         ('物流コンサルティング事業', '代表取締役', [('デポ開設支援・CRU', '代表取締役'), ('営業支援・業務支援', '代表取締役')]),
         ('物流システム事業', '正社員 1名', [('企画・導入支援', f'代表取締役・{EI[6]}'), ('開発・保守', '共同開発先（外部）')]),
         ('管理（経理・総務）', '代表取締役', [('経理・労務', '代表取締役'), ('決算・税務', '外部委託の有無は要確認')])]
LINE = RGBColor(0x80, 0x80, 0x80)
dw, mw_ = 2.35, 2.05
xs = [0.75 + i * 2.62 for i in range(4)]
ib.rect(s, 5.845 - 0.005, 2.45, 0.01, 0.55, fill=LINE)
ib.rect(s, xs[0] + dw / 2, 3.0, xs[3] - xs[0], 0.01, fill=LINE)
for x, (dn, dsub, mems) in zip(xs, DEPTS):
    ib.rect(s, x + dw / 2 - 0.005, 3.0, 0.01, 0.35, fill=LINE)
    d = clone(src_dep, s, x, 3.35, dw, 0.70)
    set_box(d, [dn, dsub])
    ib.rect(s, x + 0.20, 4.05, 0.01, 0.48 + 0.85 * (len(mems) - 1), fill=LINE)
    for j, (m1, m2) in enumerate(mems):
        yy = 4.30 + j * 0.85
        ib.rect(s, x + 0.20, yy + 0.23, 0.10, 0.01, fill=LINE)
        mb = clone(src_mem, s, x + 0.30, yy, mw_, 0.65)
        set_box(mb, [m1, m2])
for sid in (30, 31, 32, 33, 34, 35, 39, 40, 41, 42, 49, 50, 54, 72, 2, 3, 4, 8, 17, 18, 19, 20, 21, 22, 27, 28, 55, 58,
            61, 64, 65, 68, 79):
    try:
        remove(s, sid)
    except KeyError:
        pass
note(s, 0.34, 6.15, 11.0, [
    '※2026年9月30日に代表取締役1名（共同創業者）が辞任し、役員は代表者1名。取締役会・監査役の設置の有無は登記で要確認。',
    f'※従業員は2026年9月にシステム担当（{EI[6]}）、10月に利用運送担当（{EI[7]}）を採用。{EI[5]}が2026年12月末に退職予定で、業務は{EI[7]}へ引継ぎ中（要確認）。従業員はイニシャルで表記。'],
     size=8)

# ================================================================ 株主及び役員
s = S_SH
drop_pics(s)
set_lead(s, '株式は代表者と共同創業者（2026年9月に代表取締役を辞任）が50%ずつ保有。共同創業者の保有株式は譲渡実行までに'
            '整理する予定で、株式100%の譲渡を前提とする。')
yb = paste(s, '株主!B2:H15', 0.85, 2.05, 9.6, 0.78, target=1.35)
place(shape_by_id(s, 3), 0.34, yb + 0.25)
yb2 = paste(s, '取締役!B2:H15', 0.85, yb + 0.70, 9.6, 0.78, target=1.35)
note(s, 0.85, yb2 + 0.25, 9.6, [
    '※出所：法人税申告書別表二（2026年6月期）、履歴事項全部証明書。株主名簿・定款は未受領（要確認）。',
    '※共同創業者の保有株式の整理方法・時期は要確認。役員借入金（代表者2,987千円・共同創業者1,133千円）は譲渡時に精算する想定。'], size=7.5)

# ================================================================ 従業員
s = S_EMP
drop_pics(s)
set_lead(s, f'従業員は正社員{em_n}名（平均年齢{em_age:.0f}歳）。2026年9〜10月にシステム担当・利用運送担当を採用し、'
            f'2027年1月以降は{em_n27}名体制（月額給与計{pay27}千円）となる。')
yb = paste(s, '従業員!B4:Q7', 0.34, 1.6, 11.0, 0.8)
note(s, 0.34, yb + 0.10, 11.0, [
    '※2026年12月1日時点（売主様資料）。役員は含まない。氏名はイニシャル（名・姓の順）で表記。性別・賞与・雇用契約・就業規則・賃金規程は要確認。',
    '※給料手当は毎年5月に上乗せ支給の実績あり（賞与相当と推察、要確認）。退職金規程の有無は要確認。'], size=7.5)
comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 0.34, yb + 0.75, 11.0, 2.35, [
    '≪人件費の水準≫',
    f'・2027年1月以降の従業員の給与は月額計{pay27}千円（年{K(v("修正PL", "L65"))}千円、社会保険料別）。調整後EBITDAはこの体制を前提に算定。',
    '≪少人数で回る業務≫',
    '・利用運送は受注から協力会社への手配・請求までを担当者が管理し、少人数で月22〜30百万円の取扱いを回している。',
    '≪採用と引継ぎ≫',
    f'・2026年12月末に利用運送担当の{EI[5]}が退職予定。後任の{EI[7]}は2026年10月に採用済み。譲渡後の体制強化（買手からの人員の受入れ等）は協議事項。',
], head='Comment', body_dy=0.55)

# ================================================================ 拠点概要・保有設備
s = S_SITE
drop_pics(s)
remove(s, 11)
title(s, '拠点概要・保有設備')
set_text(shape_by_id(s, 2), '拠点')
set_lead(s, '本店（武蔵村山市）と東京事務所（大田区東海、東京港の大井埠頭に近い）の2拠点。倉庫・トラック等の大型資産は持たず、'
            '実運送は協力会社に委託するアセットライトな事業構造。')
yb = paste(s, '拠点(本社等)!B2:G4', 0.34, 2.06, 11.0, 0.8)
note(s, 0.34, yb + 0.08, 11.0, [f'※賃借料は{K(v("SGA", "I24"))}千円（2026年6月期）。差入保証金100千円。物件ごとの賃料・面積・契約条件は賃貸借契約書で要確認。'],
     size=7.5)
lab = clone(shape_by_id(s, 2), s, 0.34, yb + 0.45, 1.62, 0.39)
set_text(lab, '保有設備')
yb2 = paste(s, '設備!B2:H4', 0.34, yb + 0.86, 11.0, 0.8)
note(s, 0.34, yb2 + 0.08, 11.0, ['※固定資産台帳は未受領。ソフトウェアの取得価額は帳簿価額と償却額からの推定（要確認）。'], size=7.5)
comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 0.34, yb2 + 0.40, 11.0, 7.25 - yb2 - 0.40, [
    '≪アセットライトな事業構造≫',
    f'・トラック・倉庫・シャーシを自社で保有せず、実運送は協力会社、シャーシはリース・賃借（2026年6月期の賃借料（原価）{K(v("PL", "I15"))}千円）。'
    '設備投資の負担が小さく、利益が現預金として積み上がりやすい。',
    '≪拠点≫',
    '・東京事務所は東京港（大井埠頭）に近く、港湾の得意先・協力会社との行き来がしやすい立地。物件ごとの賃貸借条件は要確認。',
], head='Comment', body_dy=0.48)

# ================================================================ 財務情報詳細
s = S_FBS
remove(s, 6, 7)
yb = paste(s, "'BS(借方)'!B3:G61", 0.34, 1.52, 5.42, 0.7, target=5.6)
paste(s, "'BS (貸方)'!B3:G25", 5.88, 1.52, 5.42, 0.7, target=2.6, hmax=0.75)
ref_na = "'BS (貸方)'!B34:G51"
hna = min(0.75, 2.0 / range_height(wb, ref_na))
paste_range(s, wb, ref_na, 5.88, yb - range_height(wb, ref_na, hscale=hna), 5.42, hscale=hna, fscale=0.7)
set_lead(s, f'直近2期の貸借対照表。利益の積上げで純資産は{M(v("BS (貸方)", "E50"))}→{M(v("BS (貸方)", "F50"))}百万円に増加。'
            '第1期（2024年6月期）の貸借対照表は要確認。')

s = S_FPL
yb = paste(s, 'PL!B2:J56', 0.34, 1.5, 6.55, 0.62, target=5.75)
place(shape_by_id(s, 2), 7.06, 1.5, 4.29, 6.0)
place(shape_by_id(s, 6), 7.06, 2.08, 4.28, 5.3)
set_lead(s, f'売上高は利用運送・コンサル・システム・シャーシ賃貸・スポットの5区分。2026年6月期の経常利益は{K(v("PL", "I36"))}千円、'
            f'当期純利益は{K(v("PL", "I56"))}千円。')
fill_comment(shape_by_id(s, 6), [
    '≪売上高≫',
    '・第1期は売上高1科目で計上。第2期から事業別に区分。シャーシプール賃貸は第3期から計上。',
    '≪売上原価≫',
    '・利用運送の外注費（協力会社）が大半。システムの外注費は共同開発先への支払。賃借料はシャーシの賃借。',
    '≪営業外損益≫',
    f'・為替差損益・受取利息はFX取引によるもの（事業外）。受取家賃{K(v("PL", "I24"))}千円は転貸収入と推察（要確認）。'
    f'第3期の支払手数料{K(v("PL", "I30"))}千円は内容を要確認。',
    '≪法人税等≫',
    f'・法人税等は{K(v("PL", "E53"))}→{K(v("PL", "G53"))}→{K(v("PL", "I53"))}千円。',
], body=9, head=10, after=3)

s = S_FSGA
yb = paste(s, 'SGA!B2:J40', 0.34, 1.5, 6.55, 0.62, target=5.75)
place(shape_by_id(s, 2), 7.06, 1.5, 4.29, 6.0)
place(shape_by_id(s, 3), 7.06, 2.08, 4.28, 5.3)
set_lead(s, f'販管費は{K(sga[0])}→{K(sga[1])}→{K(sga[2])}千円。役員報酬が約半分を占め、2026年9月の役員1名の退任で'
            '第4期以降は減少する見込み。')
fill_comment(shape_by_id(s, 3), [
    '≪人件費≫',
    f'・役員報酬は2名分（第3期{K(v("SGA", "I6"))}千円）。共同創業者の退任で年{K(PH("F18"))}千円が減少する一方、'
    '従業員の採用で給料手当は増加する（正常化の調整は財務ハイライト参照）。',
    '≪営業経費≫',
    f'・接待交際費{K(v("SGA", "I11"))}千円、旅費交通費{K(v("SGA", "I13"))}千円、広告宣伝費{K(v("SGA", "I10"))}千円（物流研究会・HP等と推察）。'
    '私的利用の有無は総勘定元帳で要確認。',
    '≪支払手数料≫',
    f'・{K(v("SGA", "G23"))}→{K(v("SGA", "I23"))}千円。システム利用料・専門家報酬等と推察（要確認）。',
    '≪減価償却費≫',
    '・営業車両とソフトウェアの償却。大型の設備投資は不要な事業。',
], body=9, head=10, after=3)

# ================================================================ Appendix：沿革
s = S_HIST
set_lead(s, '2023年7月の設立と同時にデポ開設のコンサルティングを始め、同年11月に第一種貨物利用運送事業の登録を受けて利用運送を本格化。'
            '2025年以降はシステム事業と情報発信を広げている。')
yb = paste(s, '沿革!B4:C18', 0.49, 1.55, 10.71, 0.85, target=5.2)
note(s, 0.49, yb + 0.10, 10.71, ['※出所：履歴事項全部証明書、登録通知書、物流委託契約書、ICD中継ターミナル資料、コンサルティング報告書、会社HP・ニュース、'
                                 '海事プレス記事。物流研究会の第1〜7回の開催時期は要確認。'], size=7.5)

# ================================================================ Appendix：代表者の経歴と引継ぎ
s = S_CEO
title(s, '代表者の経歴と引継ぎ')
set_lead(s, '代表者は物流企業でコンテナ事業部を統括し、デポ・営業所の開設や新規事業を手がけてきた。コンサルティングは代表者のみが'
            '対応しており、譲渡後の関与と引継ぎの設計が論点となる。')
ib.rect(s, 0.34, 1.55, 4.6, 0.40, fill=ib.NAVY)
T(s, 0.50, 1.59, 4.3, 0.32, '代表取締役　清島 陽介', 12.5, ib.WHITE, True, anchor=MSO_ANCHOR.MIDDLE)
CAREER = [
    '≪前職≫',
    '・物流企業でコンテナ事業部を統括し、5つの営業所を管理。',
    '・大手自動車メーカーと共同でのコンテナデポの開設、CO2削減の取組、新規事業・営業所の立上げを経験。',
    '≪当社設立後≫',
    '・2023年7月に当社を設立。ICD中継ターミナル（山梨県）の開設をプロデュースし、名古屋エリアのコンテナヤードの運営に協力。',
    '・「ロジマネ」「海コンマッチング」を企画。物流研究会の主催、業界紙・セミナーでの発信を担う。',
    '≪確認事項≫',
    '・前職の社名・在籍期間・役職、保有資格は要確認。',
]
_, b1 = comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 0.34, 2.05, 4.6, 3.35, CAREER, head='経歴（売主様の説明による）',
                body_dy=0.55)
fill_comment(b1, CAREER, body=10, head=11, after=4)
HAND = [
    '≪現状：コンサルティングは代表者のみ≫',
    '・デポの企画・開設支援、CRUの提案ができるのは代表者だけで、受けられる件数と宣伝に限りがある（代表者談）。',
    '・利用運送の受発注・手配は従業員が担い、ロジマネで業務を標準化している。システムの開発・保守は共同開発先が担う。',
    '≪代表者の意向≫',
    '・譲渡後も経営に参画し、CLO義務化で高まる物流効率化の需要を、資本力のある企業とともに取り込みたい。',
    '≪引継ぎの方向性（弊社の想定）≫',
    '・案件の発掘は買手の営業網、企画・設計は代表者、デポの運営支援は買手の人員へと役割を分け、段階的にノウハウを移す。',
    '・ICD中継ターミナル等の提案資料を型にし、提案・試算の手順を文書化する。',
    '・関与の期間・役職・報酬、キーパーソン条項は買手と協議（要確認）。',
]
_, b2 = comment(s, shape_by_id(S_PL, 8), shape_by_id(S_PL, 9), 5.15, 1.55, 6.2, 3.85, HAND, head='属人性と引継ぎ', body_dy=0.55)
fill_comment(b2, HAND, body=9.5, head=10.5, after=3)
# 引継ぎの想定ステップ（弊社の想定）
T(s, 0.34, 5.55, 11.0, 0.28, '引継ぎの想定ステップ（弊社の想定。期間・内容は買手と協議）', 11, ib.NAVY, True)
STEPS = [('STEP 1', '譲渡直後〜6か月', '代表者が全案件を主導し、買手の担当者が同行して進め方を共有する。得意先・協力会社へのあいさつを一緒に行う。'),
         ('STEP 2', '6か月〜1年', '提案書・試算（CRU・CO2削減効果等）の型を整え、デポの運営支援と利用運送の管理を買手の担当者へ移す。'),
         ('STEP 3', '1年目以降', '代表者は新規デポの企画・大型案件・業界ネットワークづくりに集中し、買手の営業網と組んで案件数を増やす。')]
sw = (11.01 - 0.10 * 2) / 3
for i, (st, per, body) in enumerate(STEPS):
    x = 0.34 + i * (sw + 0.10)
    ib.rect(s, x, 5.90, sw, 1.30, fill=ib.PALE if i % 2 == 0 else SOFT, line=ib.GREY, shape=MSO_SHAPE.PENTAGON if i < 2 else MSO_SHAPE.RECTANGLE)
    T(s, x + 0.15, 5.96, 1.0, 0.24, st, 10, ib.BLUE, True, font=ib.NUM)
    T(s, x + 1.05, 5.97, 2.0, 0.24, per, 10, ib.NAVY, True)
    ib.textbox(s, x + 0.15, 6.26, sw - 0.55, 0.92, body, size=9, color=ib.BODY, line_sp=1.12)

# ================================================================ 保存・後処理
ib.force_white_headers(prs)
for sl in prs.slides:            # force_white_headers が白にしてしまう「本件のご照会先」（白地の見出し）を黒に戻す
    for sh in sl.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() == '本件のご照会先':
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    r.font.color.rgb = RGBColor(0, 0, 0)
prs.save(OUT)
scrub_doc_props(OUT, title='企業概要書')
print('saved', OUT, len(prs.slides))
