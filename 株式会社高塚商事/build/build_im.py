"""高塚商事 企業概要書：当社テンプレート（im_template.pptx）を複製し、案件マスターの貼付範囲を貼って作る。
使い方: python build_im.py master.xlsx 出力.pptx
"""
import sys, os, copy
SK = os.environ.get('MA_SKILL', '/home/user/github-1st/.claude/skills/ma-deal-docs/scripts')
sys.path.insert(0, SK)
import im_builder as ib
from im_paste import *
from openpyxl import load_workbook
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from openpyxl.utils import get_column_letter

MASTER, OUT = sys.argv[1:3]
wb = load_workbook(MASTER, data_only=True)
v = lambda sh, a: wb[sh][a].value
from decimal import Decimal, ROUND_HALF_UP
_r = lambda x, d=0: Decimal(str(x)).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP)   # Excelと同じ四捨五入
kk = lambda x: f'{_r(x / 1000):,}'.replace('-', '△')                 # 円→千円
mm = lambda x: f'{_r(x / 1e6):,}'.replace('-', '△')                   # 円→百万円
m1 = lambda x: f'{_r(x / 1e6, 1):,}'.replace('-', '△')
pc = lambda x: f'{_r(x * 100, 1)}%'.replace('-', '△')

# ---------------------------------------------------------------- 主要数値（すべて案件マスターから）
PH = 'PLハイライト'
S35, S36, S37, STB = (v(PH, f'{c}4') for c in 'CDEF')
OP35, OP36, OP37, OPTB = (v(PH, f'{c}8') for c in 'CDEF')
EB35, EB36, EB37, EBTB = (v(PH, f'{c}37') for c in 'CDEF')
GP36, GP37 = v(PH, 'D6'), v(PH, 'E6')
BH = 'BSハイライト'
NA, LOAN, AR, CASH, TA = v(BH, 'F20'), v(BH, 'F12'), v(BH, 'C6'), v(BH, 'C5'), v(BH, 'C21')
SOCIAL = v('ネットキャッシュ', 'C24'); ST_LOAN = v('ネットキャッシュ', 'C23')
RENT = v('不動産(賃借) ', 'H4') + v('不動産(賃借) ', 'H5')
TS = '取引先'
TOP5 = sum(v(TS, f'K{r}') for r in range(5, 10)) / v(TS, 'K16')
EM = '従業員'
emp = [(v(EM, f'E{r}'), v(EM, f'K{r}'), v(EM, f'L{r}')) for r in range(5, 25)]
N_REG = sum(1 for e in emp[1:] if e[0] == '正社員'); N_PT = sum(1 for e in emp[1:] if e[0] == 'パート')
N_NRT = sum(1 for e in emp[1:] if e[1] == '成田'); N_TKB = sum(1 for e in emp[1:] if e[1] == 'つくば')
AVG_AGE, AVG_TEN = v(EM, 'H36'), v(EM, 'J37')
SEG = '売上構成'
AR_TOP = [(v('売掛・棚卸', f'B{r}'), v('売掛・棚卸', f'C{r}')) for r in range(4, 8)]
CARRY = 99097047     # 繰越欠損金（26/5期 申告書 別表七(一)）。その他補足シートにも同値

# ---------------------------------------------------------------- テンプレートから頁構成を作る
prs = ib.open_template()
KEEP = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 23, 24, 25, 26, 27, 28, 29, 30, 34, 35, 36]
ib.keep_slides(prs, KEEP)
ib.strip_red_banners(prs); ib.fix_broken_pictures(prs)
remove_yellow(prs); remove_null_pics(prs); remove_watermark(prs)
T = {t: prs.slides[i] for i, t in enumerate(KEEP)}           # テンプレ頁番号 → スライド
idx = lambda s: list(prs.slides).index(s)
T['15b'] = ib.duplicate_slide(prs, idx(T[15]), after=idx(T[15]))          # 主要外注先
T['13b'] = ib.duplicate_slide(prs, idx(T[13]), after=idx(T[28]))          # 月次業績
# LP型頁（画像中心で優良企業として見せる頁、references/im-lp-pages.md）：テンプレ11を複製して lp_frame から組む
T['hero'] = ib.duplicate_slide(prs, idx(T[11]), after=idx(T[5]))         # 会社を一言で
T['biz'] = ib.duplicate_slide(prs, idx(T[11]), after=idx(T['hero']))     # 事業の全体像
T['site'] = ib.duplicate_slide(prs, idx(T[11]), after=idx(T[11]))        # 拠点と設備（T[11]＝事業の仕組みと実績）
T['23b'] = ib.duplicate_slide(prs, idx(T[23]), after=idx(T[23]))         # リース・レンタル設備
T['cust'] = ib.duplicate_slide(prs, idx(T[11]), after=idx(T[14]))        # 主要顧客別の売上推移（LP型）
HERE = os.path.dirname(os.path.abspath(__file__))
ICON = os.environ.get('MA_ICON', os.path.join(HERE, 'icons'))           # prep_icons.py の出力（Lucide、ISC）
PHOTO = os.environ.get('MA_PHOTO', '/home/user/github-1st/株式会社高塚商事/写真')   # 売主提供の写真（受領後に置く）
icn = lambda k, st='nv': f'{ICON}/{st}_{k}.png'
pho = lambda name, k: (f'{PHOTO}/{name}' if os.path.exists(f'{PHOTO}/{name}') else icn(k, 'card'))
KP = 'サービス指標'
kp = lambda r: v(KP, f'C{r}')
MID = RGBColor(0x15, 0x4A, 0x66)                                           # 紺地の上の一段明るい紺


def drop_pics(s):
    for sh in list(s.shapes):
        if sh.shape_type == 13:
            sh._element.getparent().remove(sh._element)


def fit(ref, target, hmax=1.0):
    return min(hmax, target / range_height(wb, ref))


def paste(s, ref, x, y, w, fs, target=None, hmax=1.0):
    hs = fit(ref, target, hmax) if target else hmax
    t = paste_range(s, wb, ref, x, y, w, hscale=hs, fscale=fs)
    return t, y + range_height(wb, ref, hscale=hs)


def title(s, text_):
    for sh in s.placeholders:
        if sh.placeholder_format.idx == 0:
            set_text(sh, text_)


CMT_H, CMT_B = shape_by_id(T[6], 8), shape_by_id(T[6], 9)        # P/LのComment枠（他頁へ複製して使う）
CMT_H = copy.deepcopy(CMT_H._element); CMT_B = copy.deepcopy(CMT_B._element)


class _El:                     # clone() に渡すための薄いラッパ
    def __init__(self, el): self._element = el


def cmt(s, x, y, w, h, lines, head='Comment', dy=0.58, body=8.5, hd=9.5):
    box = clone(_El(CMT_H), s, x, y, w, h)
    set_text(box, head)
    b = clone(_El(CMT_B), s, x, y + dy, w, h - dy - 0.05)
    fill_comment(b, lines, body=body, head=hd, after=2)
    return box, b


# ---------------------------------------------------------------- 1 表紙・2 はじめに
ib.set_cover_title(T[1], '物流・梱包業', '関東')
for sh in T[2].shapes:
    if sh.has_table:
        tb = sh.table
        for c, val in enumerate(['株式会社M&A承継機構', '田垣内　啓介', '080-4737-4326', 'tagaito_keisuke@ma-sg.co.jp']):
            para = tb.cell(1, c).text_frame.paragraphs[0]
            if para.runs:
                para.runs[0].text = val
                for r in para.runs[1:]:
                    r.text = ''
            else:
                para.add_run().text = val

# ---------------------------------------------------------------- 5 基本情報
s = T[5]
drop_pics(s); remove(s, 3, 4, 6, 7, 8)
set_lead(s, '成田空港至近の物流施設で、輸出航空貨物の梱包と東京税関許可の保税蔵置場を運営。DHL・航空貨物代理店・大手物流会社を'
            '主要顧客とし、顧客工場構内での梱包請負やフォワーダーの事務作業受託も手掛ける。')
t, yb = paste(s, '会社概要!B2:C15', 0.34, 2.06, 6.41, 0.83, target=4.85)
cmt(s, 6.95, 1.62, 4.40, max(yb, 6.6) - 1.62, [
    '≪成田空港至近の保税蔵置場を自社運営≫',
    '・2024年12月に東京税関長の許可を取得（～2030年11月）。梱包から保税蔵置・爆発物検査まで一拠点で完結できる。',
    '≪大手フォワーダー・物流会社との継続取引≫',
    f'・DHL・航空集配サービス・三徳運輸・Littelfuseジャパン・鴻池運輸の上位5社で売上の{pc(TOP5)}。担当者同士の関係が構築されている（売主談）。',
    '≪梱包ノウハウとベテラン人材≫',
    f'・段ボール裁断機によるサイズ合わせ梱包、ドライアイス保冷梱包に対応。従業員{len(emp)}名、平均勤続{AVG_TEN:.1f}年。',
    '≪身軽な資産構成≫',
    f'・不動産は保有せず倉庫・事務所は賃借（2029年4月まで）。税務上の繰越欠損金{kk(CARRY)}千円。',
    '≪収益向上の余地（弊社の評価）≫',
    f'・26/5期は前期比{pc(S37 / S36 - 1)}の増収で売上総利益が黒字に転換。進行期（6～10月）の売上高も前年同期比＋{pc(v("顧客別月次", "AI15") / v("顧客別月次", "AH15") - 1)}。固定費は取扱量の拡大で吸収でき、利益水準を引き上げる余地が大きいと想定。',
], head='本件のポイント')
note(s, 0.34, max(yb, 6.6) + 0.1, 10.9, ['※2026年7月取得の登記簿、2026年5月期の法人税申告書、株式贈与契約書、2026年10月受領の社員情報等による。'], size=7.5)

# ---------------------------------------------------------------- LP① 会社を一言で（基本情報の直後）
def icon_circle(s, k, x, y, d, fill=ib.WHITE, st='nv', line=None):
    ib.rect(s, x, y, d, d, fill=fill, line=line, lw=1.25, shape=MSO_SHAPE.OVAL)
    pad = d * 0.22
    s.shapes.add_picture(icn(k, st), Inches(x + pad), Inches(y + pad), Inches(d - pad * 2), Inches(d - pad * 2))


def flow_panel(s, x, y, w, h):
    """ヒーロー帯の右側：写真が届くまでは「当社の受託範囲」を工程アイコンで見せる。"""
    ib.rect(s, x, y, w, h, fill=MID)
    ib.textbox(s, x + 0.25, y + 0.20, w - 0.5, 0.26, '成田事業所で一括して受託する工程', size=10.5, bold=True, color=ib.ACC_L)
    steps = [('truck', '搬入'), ('pack', '梱包'), ('bond', '保税蔵置'), ('scan', '爆発物検査'), ('plane', '上屋へ搬出')]
    d = 0.70; gap = (w - 0.5 - d * len(steps)) / (len(steps) - 1); cy = y + 0.72
    for i, (k, lab) in enumerate(steps):
        cx = x + 0.25 + i * (d + gap)
        out = i in (0, 4)
        if out:
            icon_circle(s, k, cx, cy, d, fill=None, st='wh', line=ib.ACC_L)
        else:
            icon_circle(s, k, cx, cy, d)
        ib.textbox(s, cx - 0.3, cy + d + 0.07, d + 0.6, 0.25, lab, size=9.5, bold=True,
                   color=ib.ACC_L if out else ib.WHITE, align=PP_ALIGN.CENTER)
        if i < len(steps) - 1:
            ib.textbox(s, cx + d - 0.02, cy + d / 2 - 0.2, gap + 0.04, 0.36, '›', size=20, bold=True, color=ib.ACC_L,
                       align=PP_ALIGN.CENTER)
    x1 = x + 0.25 + (d + gap); x2 = x + 0.25 + 3 * (d + gap) + d
    ib.rect(s, x1, cy + d + 0.40, x2 - x1, 0.035, fill=ib.ACC_L)
    ib.textbox(s, x1, cy + d + 0.46, x2 - x1, 0.24, '当社の受託範囲（梱包～検査）', size=8.5, color=ib.ACC_L,
               align=PP_ALIGN.CENTER)


s = T['hero']
ib.lp_frame(s, '成田の輸出航空貨物を「梱包×保税」で支える会社', 'エグゼクティブサマリー')
SUB = ('輸出航空貨物の梱包 × 保税蔵置場の運営 × 顧客構内での梱包請負\n'
       '成田エアポート物流ビジネスセンターを拠点に、フォワーダーの輸出を支える')
ib.hero_band(s, f'{PHOTO}/hero.jpg', '成田空港エリアの輸出航空貨物ソリューション', ['梱包から保税まで、', '一拠点で完結する。'], SUB)
if not os.path.exists(f'{PHOTO}/hero.jpg'):
    flow_panel(s, ib.L + ib.CW - 4.90, 0.98, 4.90, 2.58)
ib.kpi_row(s, 3.80, [(f'{kp(5):.0f}', '年', f'業歴（{kp(4)}年設立）'),
                     (f'{kp(6):,.0f}', '㎡', '保税蔵置場（倉庫・2026年5月）'),
                     (f'{kp(10):.0f}', '名', f'役職員（平均勤続{kp(11):.1f}年・2026年10月）'),
                     ('2030', '年11月', '保税蔵置場の許可期限（東京税関長）')])
ib.timeline(s, 0.34, 5.04, 6.4, [('1990.5', '設立'), ('2013.6', '段ボール\n裁断機を導入'), ('2022.9', 'DHLと\n基本契約'),
                                  ('2024.8', '成田へ\n本店移転'), ('2024.12', '保税蔵置場\nの許可取得'), ('2025.6', 'DHL新千歳\nの事務受託'),
                                  ('2026.5', '倉庫契約\n（～2029.4）')], title='設立から36年の歩み')
ib.mini_bars(s, 7.15, 5.04, 4.2, ['24/5期', '25/5期', '26/5期'], [S35, S36, S37], title='売上高の推移（百万円）')
ib.textbox(s, 9.15, 5.07, 2.2, 0.26, f'26/5期は前期比＋{pc(S37 / S36 - 1)}', size=9, bold=True, color=ib.BLUE, align=PP_ALIGN.RIGHT)
note(s, 0.34, 6.95, 11.0, ['※数値は案件マスター（サービス指標・PL）。倉庫面積は定期建物転貸借契約、許可期限は保税蔵置場許可書、従業員は2026年10月の社員情報による。',
                           '※工程図は当社作成（アイコン：Lucide）。現場写真は売主様から受領後に掲載。'], size=7.5)

# ---------------------------------------------------------------- LP② 事業の全体像
s = T['biz']
ib.lp_frame(s, '事業の全体像', 'エグゼクティブサマリー')
ib.lp_head(s, '4つのサービスで、輸出航空貨物の「出荷前工程」を引き受ける',
           '成田の自社倉庫での梱包を起点に、保税蔵置・爆発物検査、顧客構内での梱包請負、フォワーダーの事務作業受託へと業務を拡げてきた。'
           '同じ顧客から複数の工程を受託でき、取引が深まりやすい。')
seg = lambda r, c='H': v(SEG, f'{c}{r}')
ib.service_cards(s, 1.95, [
    (pho('svc_pack.jpg', 'pack'), '輸出航空貨物の梱包', f'梱包収入 {mm(seg(5))}百万円（{pc(seg(5, "I"))}）※',
     '成田の倉庫で、段ボール裁断機による製品サイズに合わせた梱包、木枠梱包、ドライアイス保冷梱包に即日対応。\n\n主要顧客：航空集配サービス、DHL'),
    (pho('svc_bond.jpg', 'bond'), '保税蔵置・爆発物検査', f'梱包外収入 {mm(seg(6))}百万円（{pc(seg(6, "I"))}）',
     '2024年12月に東京税関長の許可を取得。輸出一般・冷凍冷蔵貨物の保税蔵置、爆発物検査、ラベリング、機材保管。\n\n主要顧客：鴻池運輸、DHL'),
    (pho('svc_onsite.jpg', 'factory'), '顧客構内での梱包請負', '梱包収入に含む※',
     '顧客の工場・倉庫内に従業員が常駐して梱包を請負（Littelfuse工場構内＝つくば事業所、丸全昭和運輸の倉庫内）。\n\n主要顧客：三徳運輸、Littelfuseジャパン'),
    (pho('svc_office.jpg', 'office'), '業務請負・事務作業受託', f'その他収入 {mm(seg(7))}百万円（{pc(seg(7, "I"))}）',
     'DHLの新千歳拠点での輸出入オペレーション事務（2025年6月～）、空港上屋での作業請負。\n\n主要顧客：DHL、国際空港上屋'),
], h=3.78)
ib.meaning_band(s, 5.86, ['梱包と保税を一拠点で担う体制（許可・設備・人材）を、ゼロから構築せずに得られる',
                          'DHL・鴻池運輸・航空貨物代理店・大手物流会社との継続取引を引き継げる',
                          '買手の貨物を取り込めば倉庫の稼働率を高め、賃料負担を吸収できる余地（仮説）'], h=1.08)
note(s, 0.34, 7.02, 11.0, ['※売上高は26/5期（構成比）。構内梱包請負の売上は梱包収入に含み、区分別の内訳は要確認。「買手にとっての意味」は弊社の評価。カードの図は当社作成（写真は受領後に掲載）。'], size=7.5)

# ---------------------------------------------------------------- 6 財務ハイライト（P/L）
s = T[6]
drop_pics(s)
t, yb = paste(s, 'PLハイライト!B2:F37', 0.34, 1.55, 6.62, 0.82, target=4.6)
note(s, 0.34, yb + 0.1, 6.62, [
    '※調整後EBITDA＝営業利益＋減価償却費（販管費＋製造原価）＋調整項目。進行期は2026年6～9月の試算表（4か月、年換算しない）。',
    '※24/5期・25/5期の経常利益には旧拠点家主からの立退解決金（各10,000千円、非経常）を含む。'], size=7.5)
set_lead(s, f'26/5期の売上高は{mm(S37)}百万円（前期比{pc(S37 / S36 - 1)}増）。売上総利益は黒字に転換し、調整後EBITDAも前期から'
            f'{m1(EB37 - EB36)}百万円改善。月次では営業黒字の月も出始めている。')
dhl = [v(TS, f'{c}7') for c in 'GIK']; hon = [v(TS, f'{c}14') for c in 'GIK']
place(shape_by_id(s, 8), 7.06, 1.55, 4.29, 4.05); place(shape_by_id(s, 9), 7.06, 2.1, 4.28, 3.45)
fill_comment(shape_by_id(s, 9), [
    '≪売上高≫',
    '・25/5期は本店移転（2024年8月）に合わせて旧拠点関連の取引を整理し、成田の新拠点での取引基盤づくりを進めた。',
    f'・26/5期はDHL新千歳の事務作業受託と鴻池運輸向け保税取扱の拡大で{pc(S37 / S36 - 1)}増収。',
    '≪売上総利益≫',
    f'・26/5期は{m1(GP37)}百万円の黒字に転換。拠点移転と保税許可取得の立上げを終え、新拠点の収益化が進んでいる。',
    '≪営業利益≫',
    '・月次では2025年10月に営業黒字を計上。進行期（2026年6～9月）も7月に黒字。',
    '≪成長余地（弊社の評価）≫',
    f'・倉庫賃料（月{m1(RENT)}百万円）等の固定費が中心のため、取扱量が増えるほど利益率が高まる構造。単価改定と買手の顧客・物量の取り込みで収益性の向上が見込めると想定。',
], body=8.5, head=9.5, after=2)
place(shape_by_id(s, 2), 7.06, 5.7, 4.29, 1.95); place(shape_by_id(s, 10), 7.06, 5.75, 4.28, 1.85)
fill_comment(shape_by_id(s, 10), [
    '【調整項目】',
    '≪経常的雑収入≫・鉄屑売却収入（毎期0.6～0.8百万円）は梱包作業に伴い毎期発生するため営業収益に加算',
    f'≪移転前拠点の二重賃料≫・25/5期の旧拠点家主への賃料{m1(v(PH, "D19"))}百万円は移転完了後に発生しないため加算',
    f'✓ 調整後EBITDA（26/5期）は{kk(EB37)}千円',
], body=8, head=8.5, after=1)

# ---------------------------------------------------------------- 7 財務ハイライト（B/S）
s = T[7]
drop_pics(s)
t, yb = paste(s, 'BSハイライト!B2:F21', 0.37, 1.55, 5.47, 0.875, target=5.3)
note(s, 0.37, yb + 0.3, 5.47, ['※2026年5月期末。3期推移・進行期は「財務情報詳細｜貸借対照表」に記載。千円未満の端数処理により合計が一致しない場合があります。'], size=7.5)
set_lead(s, f'不動産は保有せず、主な資産は請負未収金（{mm(AR)}百万円）と賃借倉庫の敷金・保税蔵置場の内装設備。'
            f'借入金は信用金庫・日本政策金融公庫からの長期資金が中心で、税務上の繰越欠損金{mm(CARRY)}百万円を有する。')
place(shape_by_id(s, 2), 6.08, 1.55, 5.24, 3.85); place(shape_by_id(s, 7), 6.08, 2.1, 5.22, 3.25)
fill_comment(shape_by_id(s, 7), [
    '≪流動資産≫',
    f'・請負未収金{kk(AR)}千円：' + '、'.join(f'{nm.replace("合同会社", "").replace("ジャパン", "").replace("㈱", "").replace("グローバルフォワーディング", "")} {kk(x)}千円' for nm, x in AR_TOP) + '等。翌月末回収。',
    '≪固定資産≫',
    f'・建物付属設備{kk(v("BS(借方)", "E23"))}千円：本店移転に伴う成田事業所の電源工事（2024年6月、賃借物件内の造作）。',
    f'・敷金{kk(v("BS(借方)", "E49"))}千円：航空集配サービス㈱（倉庫・事務所の転貸人）への預託。',
    '≪負債≫',
    f'・長期借入金{kk(LOAN)}千円：佐原信用金庫・日本政策金融公庫（代表者連帯保証）。2026年9月に短期借入{kk(ST_LOAN)}千円を実行。',
    f'・未払金{kk(v("BS (貸方)", "E6"))}千円には社会保険料・労働保険料{kk(SOCIAL)}千円を含む。',
], body=8.5, head=9.5, after=2)
place(shape_by_id(s, 6), 6.08, 5.5, 5.24, 2.1); place(shape_by_id(s, 8), 6.08, 5.55, 5.22, 2.0)
fill_comment(shape_by_id(s, 8), [
    '【財務の着眼点】',
    '≪運転資本≫・請負未収金は翌月末回収で、回収サイトの短い取引が中心',
    f'≪繰越欠損金≫・税務上の繰越欠損金{kk(CARRY)}千円（株式譲渡後の適用可否は要確認）',
    f'≪未払社会保険料等≫・未払金に{kk(SOCIAL)}千円を含む（納付状況は要確認）',
    f'≪敷金≫・倉庫・事務所の敷金{kk(v("BS(借方)", "E49"))}千円（返還額は原状回復の範囲による）',
], body=8, head=8.5, after=1)

# ---------------------------------------------------------------- 8 譲渡希望条件
s = T[8]
set_text(shape_by_id(s, 19), '株式100％譲渡')
set_text(shape_by_id(s, 56), '応相談')
set_text(shape_by_id(s, 256), ['既存従業員の雇用継続', '代表者は引退予定（1年更新の顧問として一定期間の関与が可能）',
                               '金融機関借入に係る代表者の連帯保証の解除', '倉庫の転貸借契約・保税蔵置場許可の継続'], size=11)
set_text(shape_by_id(s, 264), '代表者の引退に伴う事業承継')
note(s, 0.49, 7.3, 10.7, ['※付帯条件は現時点の売主意向の整理であり、詳細は個別協議のうえ確定します。'], size=7.5)

# ---------------------------------------------------------------- 10 商流
s = T[10]
title(s, '商流')
set_lead(s, '梱包資材を調達し、成田の自社倉庫と顧客構内で梱包・保税・検査サービスを提供。人材派遣・協力会社を活用し、'
            '繁閑や業務請負案件に応じた人員を確保している。')
sup = [v('仕入先', f'C{r}') for r in range(5, 9)]
set_text(shape_by_id(s, 8), ['【梱包資材】'] + [x.replace('㈲', '').replace('㈱', '') for x in sup] + ['ほか'])
set_text(shape_by_id(s, 13), ['【フォワーダー等】', 'DHL、航空集配サービス', '【物流会社】', '三徳運輸、鴻池運輸', '【メーカー】', 'Littelfuseジャパン'])
set_text(shape_by_id(s, 39), '梱包事業（主業）')
set_text(shape_by_id(s, 51), ['輸出航空貨物の梱包', '（成田の自社倉庫）'])
set_text(shape_by_id(s, 52), ['構内梱包請負', '（顧客工場・倉庫内）'])
set_text(shape_by_id(s, 46), '保税・物流サービス')
set_text(shape_by_id(s, 49), ['保税蔵置・保税取扱'])
set_text(shape_by_id(s, 50), ['爆発物検査・ラベリング'])
set_text(shape_by_id(s, 47), '業務請負')
set_text(shape_by_id(s, 55), ['事務作業受託', '（DHL新千歳）'])
set_text(shape_by_id(s, 56), ['作業請負', '（空港上屋）'])
set_text(shape_by_id(s, 25), ['業務請負・人材派遣', '（グローバル人材バンク等）'], size=9)
set_text(shape_by_id(s, 26), ['構内梱包・パレット作成', '（ベルパック・三徳運輸等）'], size=9)

# ---------------------------------------------------------------- LP③ 事業の仕組みと取引実績（テンプレ11）
s = T[11]
ib.lp_frame(s, '事業の仕組みと取引実績', '事業概要')
ib.lp_head(s, '梱包した貨物を、そのまま自社の保税蔵置場で蔵置・検査できる',
           '荷主・フォワーダーから搬入された輸出貨物を、同じ倉庫内で梱包し、保税蔵置・爆発物検査・ラベリングまで行って上屋へ送り出す。'
           '工程ごとに別の業者へ貨物を移す必要がない。')
STEPS = [('truck', '搬入', '荷主・フォワーダー\nから倉庫へ'), ('pack', '梱包', 'サイズ合わせ・木枠\nドライアイス保冷'),
         ('bond', '保税蔵置', '自社の保税蔵置場で\n輸出許可まで蔵置'), ('scan', '検査・ラベリング', '爆発物検査・検量\nラベリング'),
         ('plane', '上屋へ搬出', '航空会社・上屋へ\n（フォワーダー手配）')]
x0, wbx, gap, y0 = 0.34, 2.02, 0.225, 2.02
for i, (k, h1, b1) in enumerate(STEPS):
    x = x0 + i * (wbx + gap)
    on = 1 <= i <= 3
    ib.rect(s, x, y0, wbx, 1.42, fill=ib.PALE if on else ib.WHITE, line=ib.BLUE if on else ib.GREY, lw=1.0 if on else 0.75)
    icon_circle(s, k, x + wbx / 2 - 0.31, y0 + 0.10, 0.62, fill=ib.NAVY if on else ib.GREY, st='wh' if on else 'nv')
    ib.textbox(s, x + 0.05, y0 + 0.76, wbx - 0.1, 0.24, h1, size=10.5, bold=True, color=ib.NAVY, align=PP_ALIGN.CENTER)
    ib.textbox(s, x + 0.05, y0 + 1.0, wbx - 0.1, 0.40, b1, size=8.3, color=ib.BODY, align=PP_ALIGN.CENTER, line_sp=1.0)
    if i < len(STEPS) - 1:
        ib.textbox(s, x + wbx, y0 + 0.5, gap, 0.36, '›', size=20, bold=True, color=ib.BLUE, align=PP_ALIGN.CENTER)
xa = x0 + (wbx + gap); xb = x0 + 3 * (wbx + gap) + wbx
ib.rect(s, xa, y0 + 1.50, xb - xa, 0.035, fill=ib.BLUE)
ib.textbox(s, xa, y0 + 1.55, xb - xa, 0.22, '当社の受託範囲（梱包～保税蔵置～検査・ラベリング）', size=8.5, bold=True, color=ib.BLUE,
           align=PP_ALIGN.CENTER)
# 成田事業所でできること（アイコン付きの6項目）
ib.lp_bar(s, 0.34, 3.86, 11.01, '成田事業所でできること', sub='設備は固定資産台帳・リース契約、許可は保税蔵置場許可書による', h=0.36, size=12)
CAN = [('cut', '段ボール裁断機で\nサイズ合わせ梱包'), ('hammer', '木枠・木箱の梱包\n（パネルソー等）'), ('snow', 'ドライアイス\n保冷梱包'),
       ('bond', '輸出冷凍冷蔵貨物\nの保税蔵置'), ('scan', '爆発物検査・\nラベリング'), ('fork', 'フォークリフト\n2台（リース）')]
cwid = (11.01 - 0.1 * 5) / 6
for i, (k, t_) in enumerate(CAN):
    x = 0.34 + i * (cwid + 0.1)
    ib.rect(s, x, 4.30, cwid, 0.72, fill=ib.SOFT, line=ib.GREY)
    icon_circle(s, k, x + 0.08, 4.38, 0.56, fill=ib.WHITE, line=ib.GREY)
    ib.textbox(s, x + 0.68, 4.40, cwid - 0.72, 0.55, t_, size=8.5, bold=True, color=ib.NAVY, line_sp=1.05,
               anchor=ib.MSO_ANCHOR.MIDDLE)
cv = lambda r, c: v(TS, f'{c}{r}')
ib.case_cards(s, 5.15, [
    ('DHL：梱包から新千歳の事務受託まで', 'DHLグローバルフォワーディングジャパン㈱',
     f'2022年9月の基本契約に基づき梱包・保税取扱・爆発物検査を受託。2025年6月からは新千歳拠点の輸出入オペレーション事務も受託し、'
     f'26/5期の売上は{m1(cv(7, "K"))}百万円（前期{m1(cv(7, "I"))}百万円）。'),
    ('鴻池運輸：保税許可の取得で取引が拡大', '鴻池運輸㈱｜保税蔵置場許可（2024年12月）の取得後',
     f'保税取扱・爆発物検査・ラベリングを受託。許可取得後の26/5期は{m1(cv(9, "K"))}百万円と、'
     f'前期（{m1(cv(9, "I"))}百万円）の約{cv(9, "K") / cv(9, "I"):.1f}倍に拡大。'),
    ('Littelfuse：工場構内に常駐して梱包', 'Littelfuseジャパン合同会社｜つくば事業所',
     f'電子部品メーカーの工場構内（茨城県稲敷市）に従業員が常駐し梱包を請負。売上は3期とも'
     f'{min(cv(8, c) for c in "GIK") / 1e6:.0f}～{max(cv(8, c) for c in "GIK") / 1e6:.0f}百万円で安定（26/5期{m1(cv(8, "K"))}百万円）。'),
], h=1.72)
note(s, 0.34, 6.98, 11.0, ['※売上高は案件マスター（取引先シート）。取引内容は契約書・総勘定元帳・代表者ヒアリングによる。工程図は当社作成（アイコン：Lucide）。'], size=7.5)

# ---------------------------------------------------------------- LP④ 成田事業所（保税蔵置場）と設備
s = T['site']
ib.lp_frame(s, '成田事業所（保税蔵置場）と設備', '事業概要')
ib.lp_head(s, '成田空港エリアの物流施設に、保税蔵置場と梱包設備を備える',
           '成田空港が立地する芝山町の「成田エアポート物流ビジネスセンター」で5F倉庫と2F事務所を賃借。倉庫は東京税関長の許可を受けた'
           '保税蔵置場で、梱包設備とリースのフォークリフトで運営している。')
# 左：建物の模式図（写真が届けば写真に差し替え）
bx, by, bw, bh = 0.34, 1.95, 5.15, 3.05
if os.path.exists(f'{PHOTO}/site.jpg'):
    ib.photo_tile(s, f'{PHOTO}/site.jpg', bx, by, bw, bh, caption='成田事業所')
else:
    ib.rect(s, bx, by, bw, bh, fill=ib.ICE)
    icon_circle(s, 'building', bx + 0.22, by + 0.2, 0.62, fill=ib.NAVY, st='wh')
    ib.textbox(s, bx + 0.95, by + 0.22, 4.0, 0.3, '成田エアポート物流ビジネスセンター', size=11.5, bold=True, color=ib.NAVY)
    ib.textbox(s, bx + 0.95, by + 0.50, 4.0, 0.25, '千葉県山武郡芝山町岩山148-15（本社・成田事業所）', size=8.5, color=ib.NOTE)
    fx, fw = bx + 0.45, bw - 0.9
    ib.rect(s, fx, by + 1.00, fw, 0.78, fill=ib.NAVY)
    icon_circle(s, 'bond', fx + 0.14, by + 1.11, 0.56, fill=ib.WHITE)
    ib.textbox(s, fx + 0.82, by + 1.08, fw - 0.9, 0.3, f'5F　倉庫 {v("不動産(賃借) ", "E4"):,.0f}㎡', size=12, bold=True, color=ib.WHITE)
    ib.textbox(s, fx + 0.82, by + 1.40, fw - 0.9, 0.3, '保税蔵置場（輸出一般・冷凍冷蔵）・梱包作業場', size=9, color=ib.ACC_L)
    ib.textbox(s, fx, by + 1.80, fw, 0.32, '⋮', size=14, bold=True, color=ib.NOTE, align=PP_ALIGN.CENTER)
    ib.rect(s, fx, by + 2.12, fw, 0.56, fill=ib.BLUE)
    icon_circle(s, 'office', fx + 0.14, by + 2.17, 0.46, fill=ib.WHITE)
    ib.textbox(s, fx + 0.82, by + 2.24, fw - 0.9, 0.3, f'2F　事務所 {v("不動産(賃借) ", "E5"):,.2f}㎡ ｜ 本社', size=11, bold=True, color=ib.WHITE)
    ib.textbox(s, bx + 0.2, by + bh - 0.30, bw - 0.4, 0.24, '※当社の賃借部分のみを示す模式図（他フロアは省略）。写真は受領後に掲載。',
               size=7.5, color=ib.NOTE)
# 右：数字タイル（2×3）
tx, tw, th, tg = 5.70, 1.79, 0.98, 0.10
TILES = [(f'{kp(6):,.0f}', '㎡', '倉庫（保税蔵置場）'), ('2030', '年11月', '保税蔵置場の許可期限'),
         ('2029', '年4月', '倉庫・事務所の契約期間満了'), (f'{kp(13):.0f}', '台', 'フォークリフト（リース）'),
         (f'{kp(14):.0f}', '台', '段ボール裁断機（保有）'), (f'{kp(12):.0f}', '名', '勤続10年以上の従業員（役員除く）')]
for i, (big, unit, lab) in enumerate(TILES):
    ib.kpi_tile(s, tx + (i % 3) * (tw + tg), by + (i // 3) * (th + 0.12), tw, th, big, unit, lab, big_size=24)
ib.textbox(s, tx, by + 2.25, 5.57, 0.75,
           '倉庫・事務所は定期建物転貸借（2026年5月～2029年4月、中途解約不可）。保税蔵置場は内部監査人による評価・監査の'
           '税関への提出などを条件とする許可で、管理体制の継続が求められる。', size=8.5, color=ib.BODY, line_sp=1.15)
# 下：主な設備（保有・リース）
ib.lp_bar(s, 0.34, 5.15, 11.01, '主な設備（保有・リース）', sub='一覧は「保有設備・許認可」「リース・レンタル設備」頁', h=0.36, size=12)
EQ = [('cut', '段ボール裁断機', '保有（2013年）'), ('boxes', 'アームステッチャー', '保有（2013年）'), ('hammer', 'パネルソー等（中古2台）', '保有（2013年）'),
      ('chassis', '冷凍コンテナ用シャーシ', '保有（2024年）'), ('fork', 'フォークリフト 2台', 'リース（～2029年6月）'), ('cctv', '防犯カメラ一式', 'リース（～2031年7月）')]
for i, (k, h1, b1) in enumerate(EQ):
    x = 0.34 + i * (cwid + 0.1)
    ib.rect(s, x, 5.59, cwid, 1.38, fill=ib.WHITE, line=ib.GREY)
    icon_circle(s, k, x + cwid / 2 - 0.30, 5.67, 0.60, fill=ib.PALE)
    ib.textbox(s, x + 0.05, 6.33, cwid - 0.1, 0.26, h1, size=9, bold=True, color=ib.NAVY, align=PP_ALIGN.CENTER)
    ib.textbox(s, x + 0.05, 6.60, cwid - 0.1, 0.24, b1, size=8, color=ib.NOTE, align=PP_ALIGN.CENTER)
note(s, 0.34, 7.1, 11.0, ['※面積は定期建物転貸借契約、許可期限は保税蔵置場許可書、設備は固定資産台帳（2026年5月期末）・リース契約書、従業員は社員情報による。アイコン：Lucide。'], size=7.5)

# ---------------------------------------------------------------- 12 特徴・強み・成長性
s = T[12]
FEAT = {14: ('成田空港至近で東京税関許可の保税蔵置場を自社運営',
             '2024年12月に保税蔵置場許可（輸出一般貨物・輸出冷凍冷蔵貨物、～2030年11月）を取得。設備・管理体制・保税業務の知見が求められ新規参入の障壁となる許認可であり、梱包から保税蔵置・爆発物検査までを一拠点で完結できる。'),
        20: ('スピード梱包と特殊梱包のノウハウ',
             '段ボール裁断機により製品サイズに合わせた梱包材を即時に作成でき、短時間でのサイズ合わせ梱包が可能。ドライアイス保冷梱包や大手フォワーダーの指定仕様にも対応し、即日対応を求める航空貨物のニーズに応える。'),
        29: ('保税機能の活用と取扱量拡大の余地（仮説）',
             '26/5期は保税取扱・爆発物検査、フォワーダーの事務作業受託が伸長。営業基盤・物流網を持つ買手と組むことで倉庫稼働率を高め、固定費（倉庫賃料）を吸収できる余地があると想定。冷凍貨物等の新たな需要も出てきている（売主談）。')}
for sid, (h1, b1) in FEAT.items():
    set_box(shape_by_id(s, sid), [h1, b1])

# ---------------------------------------------------------------- 13 売上区分別の推移
s = T[13]
drop_pics(s)
title(s, '売上区分別の推移')
set_lead(s, f'梱包収入が売上の約{seg(5, "I") * 100:.0f}%を占める主力。26/5期は保税取扱・爆発物検査（梱包外収入）とDHL向け業務請負（その他収入）が伸長し、'
            '梱包の周辺業務へ収益源が拡がりつつある。')
t, yb = paste(s, '売上構成!B3:I9', 0.34, 1.55, 11.0, 0.85, target=2.3)
cd = CategoryChartData()
cd.categories = ['24/5期', '25/5期', '26/5期']
for r in (5, 6, 7, 8):
    cd.add_series(v(SEG, f'B{r}').split('（')[0], [round(v(SEG, f'{c}{r}') / 1e6, 1) for c in 'DFH'])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.34), Inches(yb + 0.2), Inches(5.0), Inches(7.15 - yb - 0.2), cd)
ch = gf.chart
ch.has_title = True; ch.chart_title.text_frame.text = '売上区分別の推移（百万円）'
for p in ch.chart_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.size = Pt(10); r.font.bold = True; r.font.name = JP
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.RIGHT; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(8.5); ch.legend.font.name = JP
ch.value_axis.tick_labels.font.size = Pt(8); ch.category_axis.tick_labels.font.size = Pt(9)
ch.value_axis.has_major_gridlines = True
ch.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xE9)
for i, col in enumerate(['0B3041', '0889C9', '9DC3E6', 'BFBFBF']):
    ser = ch.plots[0].series[i]
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = RGBColor.from_string(col)
ch.plots[0].gap_width = 60
cmt(s, 5.55, yb + 0.2, 5.8, 7.15 - yb - 0.2, [
    '≪梱包収入≫',
    f'・{mm(seg(5, "D"))}→{mm(seg(5, "F"))}→{mm(seg(5))}百万円。25/5期は本店移転に合わせて三徳運輸・航空集配サービス向けへ取引を拡げ、26/5期も同水準を維持。',
    '≪梱包外収入（保税・輸出入作業）≫',
    f'・24/5期は旧拠点家主向けの輸出入作業が中心（{mm(seg(6, "D"))}百万円）。2024年12月の保税蔵置場許可の取得後、26/5期は鴻池運輸向け保税取扱・爆発物検査の拡大で{mm(seg(6))}百万円。',
    '≪その他収入（業務請負等）≫',
    f'・24/5期はDHL向け業務請負が中心（{mm(seg(7, "D"))}百万円）。2025年6月からは新千歳拠点での事務作業受託を新たに開始し、26/5期は{mm(seg(7))}百万円。',
])

# ---------------------------------------------------------------- 14 主要得意先／15 仕入先／15b 外注先
s = T[14]
drop_pics(s); title(s, '主要得意先の推移')
t, yb = paste(s, '取引先!B2:M16', 0.34, 1.55, 11.0, 0.72, target=4.9)
note(s, 0.34, yb + 0.15, 11.0, [v(TS, 'B18'), '※三徳運輸向けは丸全昭和運輸㈱倉庫内での構内梱包、Littelfuseジャパン向けは同社工場構内での梱包（つくば事業所）。'], size=7.5)
set_lead(s, f'上位5社で26/5期売上の{pc(TOP5)}を占める。本店移転を機に、三徳運輸・航空集配サービス・鴻池運輸といった'
            '大手物流会社・フォワーダーとの取引を拡大している。')

# ---------------------------------------------------------------- LP⑤ 主要顧客別の売上推移（顧客別月次シート）
s = T['cust']
CM = '顧客別月次'
assert v(CM, 'AL3') == '主要顧客' and v(CM, 'B15') == '合計' and str(v(CM, 'AH3')).startswith('前年同期') and str(v(CM, 'AI3')).startswith('進行期')
cm_m = [v(CM, f'{CLx}3') for CLx in [get_column_letter(c) for c in range(3, 32)]]
cm = lambda r, c: v(CM, f'{get_column_letter(c)}{r}') or 0
TOT = [cm(15, c) for c in range(3, 32)]
PY, CY = v(CM, 'AH15'), v(CM, 'AI15')
i_max = max(range(len(TOT)), key=lambda i: TOT[i])
assert i_max == len(TOT) - 1                                        # 2026年10月が期間中の最高（下の文言の前提）
GR = {nm: v(CM, f'AJ{r}') for r, nm in ((4, 'kks'), (5, 'san'), (6, 'dhl'))}
ib.lp_frame(s, '主要顧客別の売上推移', '事業概要')
ib.lp_head(s, f'主要顧客との取引が拡大し、進行期は前年同期比＋{pc(CY / PY - 1)}で推移',
           f'DHL・三徳運輸・航空集配サービス向けが伸長。2026年10月の月次売上高は{m1(TOT[-1])}百万円と、'
           f'データのある2024年6月以降で最高となった。')
ib.kpi_row(s, 1.92, [(m1(CY), '百万円', '進行期の売上高（2026年6～10月）'),
                     (f'+{_r(CY / PY * 100 - 100, 1)}', '%', f'前年同期比（25年6～10月 {m1(PY)}百万円）'),
                     (m1(TOT[-1]), '百万円', '2026年10月の月次売上高（期間中の最高）'),
                     (f'+{_r(GR["dhl"] * 100, 0)}', '%', 'DHL向けの前年同期比')], h=1.0, big_size=28)
# 左：月次の積上げ棒（顧客別）
SER = [(4, '航空集配サービス', '0B3041'), (5, '三徳運輸', '2F6E9A'), (6, 'DHL', '0889C9'), (7, 'Littelfuseジャパン', '6FB6E3'),
       (8, '鴻池運輸', 'A9CFEA')]
cd = CategoryChartData()
cd.categories = [m for m in cm_m]
for r, nm, _ in SER:
    cd.add_series(nm, [round(cm(r, c) / 1e6, 1) for c in range(3, 32)])
cd.add_series('その他', [round((cm(15, c) - sum(cm(r, c) for r, _, _ in SER)) / 1e6, 1) for c in range(3, 32)])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.34), Inches(3.08), Inches(7.0), Inches(3.82), cd)
ch = gf.chart
ch.has_title = True; ch.chart_title.text_frame.text = '顧客別の月次売上高（百万円、2024年6月～2026年10月）'
for p_ in ch.chart_title.text_frame.paragraphs:
    for r_ in p_.runs:
        r_.font.size = Pt(9.5); r_.font.bold = True; r_.font.name = JP
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(8); ch.legend.font.name = JP
ch.value_axis.tick_labels.font.size = Pt(8); ch.category_axis.tick_labels.font.size = Pt(7)
ch.value_axis.has_major_gridlines = True
ch.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xE9)
for i, (_, _, col) in enumerate(SER + [(0, '', 'D9D9D9')]):
    ser = ch.plots[0].series[i]
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = RGBColor.from_string(col)
ch.plots[0].gap_width = 40; ch.plots[0].overlap = 100
# 右：主要顧客の前年同期比較（顧客別月次シートの要約）
ib.lp_bar(s, 7.55, 3.08, 3.80, '6～10月の前年同期比較', h=0.36, size=11)
t, yb = paste(s, f"{CM}!AL3:AO10", 7.55, 3.50, 3.80, 0.82)
ib.textbox(s, 7.55, yb + 0.10, 3.80, 1.0,
           '大手フォワーダー（DHL）と物流会社（三徳運輸・航空集配サービス）の3社が伸びを牽引。'
           '同じ顧客から梱包・保税・業務請負を重ねて受託でき、取引の深掘りが進んでいる（弊社の評価）。',
           size=8.5, color=ib.BODY, line_sp=1.15)
note(s, 0.34, 7.0, 11.0, ['※顧客先別売り上げ一覧表（2026年12月受領）。各期の合計はPL・試算表の売上高と一致（千円未満の差あり）。2026年10月は売上高のみ（試算表未受領）。'], size=7.5)

SP = '仕入先'
top3 = sum(v(SP, f'J{r}') for r in (5, 6, 7)) / v(SP, 'J16')
s = T[15]
drop_pics(s); title(s, '主要仕入先の推移')
t, yb = paste(s, '仕入先!B2:K16', 0.34, 1.55, 11.0, 0.72, target=4.9)
note(s, 0.34, yb + 0.15, 11.0, [v(SP, 'B18')], size=7.5)
set_lead(s, f'梱包資材は宮崎商会・山田ダンボール・ユーエムパッケージの3社で26/5期仕入の{pc(top3)}。資材は案件ごとに都度調達しており、'
            '取引先の分散も可能な汎用的な資材が中心。')

OS = '外注先'
s = T['15b']
drop_pics(s); title(s, '主要外注先の推移')
for sh in list(s.shapes):
    if sh.has_table:
        sh._element.getparent().remove(sh._element)
t, yb = paste(s, '外注先!B2:L16', 0.34, 1.55, 11.0, 0.72, target=4.9)
note(s, 0.34, yb + 0.15, 11.0, [v(OS, 'B18')], size=7.5)
set_lead(s, f'外注費は26/5期{mm(v(OS, "K16"))}百万円。DHL向け業務請負の人員（グローバル人材バンク）が約半分を占め、売上側のDHL業務請負と対応している。'
            f'24/5期は㈱龍原への梱包作業の外注（{mm(v(OS, "G11"))}百万円）が中心だった。')

# ---------------------------------------------------------------- 17 組織図
s = T[17]
for sid in (49, 50, 19, 20, 55, 8, 58, 65, 68):
    remove(s, sid)
set_lead(s, '代表取締役の下、部長が業務全般を統括。成田事業所（梱包・保税）とつくば事業所（顧客工場構内）の2拠点体制で、'
            '繁閑や業務請負案件には人材派遣・協力会社を組み合わせて対応している。')
set_box(shape_by_id(s, 72), ['株主', '庄司 和夫（100%）'])
set_box(shape_by_id(s, 30), ['庄司　和夫', '代表取締役（No.1）'])
set_box(shape_by_id(s, 31), ['成田事業所', f'部長 {v(EM, "D6")}氏（No.2）'])
set_box(shape_by_id(s, 32), ['梱包・保税', f'正社員 {sum(1 for e in emp[1:] if e[1] == "成田" and e[0] == "正社員") - 2}名'])
set_box(shape_by_id(s, 33), ['総務経理・見積', '正社員1・パート1'])
for i_, y_ in ((32, 5.18), (33, 5.97)):                                  # 2行目が折り返さない幅に広げる
    place(shape_by_id(s, i_), 1.57, y_, 1.55)
set_box(shape_by_id(s, 34), ['つくば事業所', '顧客工場構内'])
set_box(shape_by_id(s, 35), ['構内梱包', f'正社員 {N_TKB}名'])
set_box(shape_by_id(s, 39), ['外部人材', '派遣・業務請負'])
set_box(shape_by_id(s, 40), ['新千歳の事務', '業務請負'])
set_box(shape_by_id(s, 41), ['協力会社', '構内梱包・資材加工'])
set_box(shape_by_id(s, 42), ['構内梱包', 'ベルパック等'])
set_box(shape_by_id(s, 54), ['パレット作成', '印東木材'])
place(shape_by_id(s, 2), 3.86, 5.0, 0.0, 0.56)
set_box(shape_by_id(s, 82), ['【人員構成】', f'　取締役：1名', f'　正社員：{N_REG}名', f'　パート：{N_PT}名', f'　合計　：{len(emp)}名'])
# 代表 → 各部門の線（テンプレートのL字コネクタを外したので直線で引き直す）
def ln(x1, y1, x2, y2):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = RGBColor(0x80, 0x80, 0x80); c.line.width = Pt(0.75)
ln(5.845, 3.69, 5.845, 4.0)
ln(2.015, 4.0, 9.355, 4.0)
for xc in (2.015, 4.445, 7.075, 9.355):
    ln(xc, 4.0, xc, 4.30)
note(s, 0.34, 7.3, 10.9, ['※人数は2026年10月時点の社員情報（代表者を除く）。総務経理はつくば事業所の事務も兼務。DHL新千歳業務の管理責任者は部長。'], size=7.5)

# ---------------------------------------------------------------- 18 株主及び役員
s = T[18]
drop_pics(s)
set_lead(s, '発行済株式1,000株の全てを代表取締役の庄司和夫氏が保有（2025年11月に前株主2名から贈与により取得）。取締役は1名で、所有と経営が一致している。')
t, yb = paste(s, '株主!B2:H15', 0.85, 2.0, 9.6, 0.78)
place(shape_by_id(s, 3), 0.34, yb + 0.35)
t, yb2 = paste(s, '取締役!B2:H15', 0.85, yb + 0.85, 9.6, 0.78)
note(s, 0.85, yb2 + 0.65, 9.6, [v('株主', 'B17'), '※取締役は1名（監査役なし）。2024年8月の本店移転に伴い重任登記。'], size=7.5)

# ---------------------------------------------------------------- 19 従業員
s = T[19]
drop_pics(s)
set_lead(s, f'代表者を含め{len(emp)}名（正社員{N_REG}名・パート{N_PT}名、平均年齢{AVG_AGE:.1f}歳・平均勤続{AVG_TEN:.1f}年）。'
            '成田は保税（NACCS）・梱包の経験者、つくばは勤続10年超のベテランが中心。')
t, yb = paste(s, '従業員!B4:Q24', 0.34, 1.5, 11.0, 0.72, target=5.45)
note(s, 0.34, yb + 0.08, 11.0, ['※2026年10月受領の社員情報。年齢・勤続年数は2026年10月1日時点。月額給与は基本給＋諸手当（時間外・賞与除く）。従業員はイニシャル（名・姓の順）で記載。'], size=7.5)

# ---------------------------------------------------------------- 20 拠点概要
s = T[20]
drop_pics(s); remove(s, 11)
title(s, '拠点概要')
set_lead(s, '本社・成田事業所は成田エアポート物流ビジネスセンター内（5F倉庫・2F事務所）を定期建物転貸借で賃借。2026年5月から3年間'
            '（中途解約不可）の契約で、倉庫部分が保税蔵置場として許可を受けている。')
set_text(shape_by_id(s, 2), '賃借物件')
t, yb = paste(s, "'不動産(賃借) '!B3:J6", 0.34, 2.05, 11.0, 0.7)
yb = max(yb + 0.3, 4.7)
cmt(s, 0.34, yb, 5.4, 7.15 - yb, [
    '≪保税蔵置場の概要≫',
    '・名称：株式会社高塚商事 成田 保税蔵置場',
    '・許可：東京税関長 東関第395号（2024年12月17日付）、許可期間2024年12月24日～2030年11月30日',
    '・蔵置貨物：輸出一般貨物及び輸出冷凍冷蔵貨物（営業用）',
    '・主な条件：内部監査人による評価・監査を原則毎年実施し税関へ提出、帳簿の2年間保存等',
], head='保税蔵置場')
cmt(s, 5.95, yb, 5.4, 7.15 - yb, [
    '≪その他の作業場所≫',
    '・つくば事業所：Littelfuseジャパン合同会社の工場構内（茨城県稲敷市）で構内梱包',
    '・丸全昭和運輸㈱倉庫内：協力会社と共同で構内梱包',
    '・DHL新千歳（北海道千歳市）：事務作業受託',
    '≪旧拠点≫',
    '・2024年8月まで千葉県山武郡芝山町菱田で操業',
], head='その他の作業場所')
note(s, 0.34, 7.25, 10.9, ['※保税蔵置場許可書の面積は1,825㎡、2026年5月からの転貸借契約の倉庫面積は1,567㎡（差異の理由は要確認）。'], size=7.5)

# ---------------------------------------------------------------- 23 保有設備・許認可
s = T[23]
title(s, '保有設備・許認可')
set_lead(s, f'保有設備は成田事業所の電源工事（簿価{kk(v("設備", "J3"))}千円）と段ボール裁断機・木材加工機等で、大半は償却済み'
            f'（簿価合計{kk(v("設備", "J13"))}千円）。許認可の中核は東京税関長の保税蔵置場許可（2030年11月まで）。')
t, yb = paste(s, '設備!B2:K13', 0.34, 1.55, 11.0, 0.76)
note(s, 0.34, yb + 0.03, 11.0, ['※固定資産台帳（2026年5月期末）。取得原価には少額減価償却資産（313千円）を含む。旧拠点所在の建物・構築物は現存の有無を要確認。'
                                 'リース・レンタル設備は次頁。'], size=7.5)
ib.section_bar(s, 0.34, yb + 0.40, 2.6, '許認可等', h=0.30, size=10.5)
t, yb3 = paste(s, '許認可!B3:E6', 0.34, yb + 0.76, 11.0, 0.76, target=1.0)

# ---------------------------------------------------------------- 23b リース・レンタル設備（リースシート）
s = T['23b']
title(s, 'リース・レンタル設備')
LS = 'リース'
kinds = [v(LS, f'C{r}') for r in range(4, 10)]
n_ls, n_rt = kinds.count('リース'), kinds.count('レンタル')
set_lead(s, f'フォークリフト・防犯カメラ・複合機はリース、ユニットハウス等はレンタルで調達（{n_ls + n_rt}件、月額計{kk(v(LS, "G10"))}千円）。'
            f'未経過リース料は{kk(v(LS, "I10"))}千円で、設備投資の負担を抑えた運営となっている。')
t, yb = paste(s, 'リース!B3:J10', 0.34, 1.55, 11.0, 0.8)
note(s, 0.34, yb + 0.03, 11.0, [v(LS, 'B12')], size=7.5)
y0 = yb + 0.42
cmt(s, 0.34, y0, 5.4, 7.15 - y0, [
    '≪着眼点≫',
    f'・リース・レンタルの月額計{kk(v(LS, "G10"))}千円は年換算{kk(v(LS, "G10") * 12)}千円で、26/5期売上高の{pc(v(LS, "G10") * 12 / S37)}。',
    '・保有設備は大半が償却済みで、設備の調達はリース・レンタルが中心。',
    f'・主力のフォークリフト（8FB30）は{str(v(LS, "F4")).split("～")[1].split("（")[0]}まで。倉庫・事務所の契約満了（2029年4月）と時期が近く、'
    '拠点の契約更新と合わせて見直す時期になると想定。',
    '・リース資産・リース債務はB/Sに計上されておらず、賃借料（原価・販管費）として処理していると推察（要確認）。',
], head='Comment')
cmt(s, 5.95, y0, 5.4, 7.15 - y0, [
    '≪確認事項≫',
    '・フォークリフト（7FB30）：リース開始日と台数（支払予定表は2027年3月までの12か月分のみ）',
    '・ユニットハウス3棟：設置場所（成田事業所・つくば事業所のいずれか）',
    '・フォークリフト（8FB30）：保守点検契約の有無（リースには保守を含まない）',
    '・株式譲渡に際してリース会社の承諾が必要な条項の有無',
], head='要確認事項')

# ---------------------------------------------------------------- 25-28 財務情報詳細（財務入力シートをそのまま貼る）
s = T[25]
remove(s, 6, 7)
t, yb = paste(s, "'BS(借方)'!B3:G61", 0.34, 1.52, 5.42, 0.7, target=5.7)
t, yb2 = paste(s, "'BS (貸方)'!B3:G25", 5.88, 1.52, 5.42, 0.7, target=2.8, hmax=0.7)
ref_na = "'BS (貸方)'!B34:G51"
hna = min(0.7, 2.6 / range_height(wb, ref_na))
paste_range(s, wb, ref_na, 5.88, yb - range_height(wb, ref_na, hscale=hna), 5.42, hscale=hna, fscale=0.7)
set_lead(s, '直近3期と進行期（2026年9月末）の貸借対照表。25/5期は本店移転に伴う建物付属設備・敷金の計上と長期借入金の調達により総資産が増加した。')

s = T[26]
t, yb = paste(s, 'PL!B3:L56', 0.34, 1.5, 7.3, 0.62, target=5.5)
place(shape_by_id(s, 2), 7.8, 1.45, 3.55, 6.1); place(shape_by_id(s, 6), 7.8, 2.05, 3.53, 5.4)
fill_comment(shape_by_id(s, 6), [
    '≪売上高≫',
    '・梱包収入・梱包外収入（保税・輸出入作業）・その他収入（業務請負）・賃貸収入の4区分。月末締め・翌月末回収。',
    '≪売上原価≫',
    '・製造原価報告書で計上。賃金・外注費・倉庫賃料など固定的な費用が大半。',
    '≪営業外損益≫',
    '・24/5期・25/5期の雑収入には旧拠点家主からの立退解決金（各10百万円・非経常）を含む。鉄屑売却収入は毎期発生。',
    '・支払利息は26/5期885千円（信用保証料106千円を含む）。',
    '≪進行期（2026年6～9月）≫',
    f'・売上高{m1(STB)}百万円（4か月、試算表）。7月は営業黒字を計上。',
], body=8, head=9, after=2)
set_lead(s, f'26/5期の売上高は{mm(S37)}百万円（前期比{pc(S37 / S36 - 1)}増）。新拠点での保税取扱と業務請負の拡大により増収に転じた。')

s = T[27]
t, yb = paste(s, 'CR!B5:L51', 0.34, 1.5, 7.3, 0.62, target=5.75)
place(shape_by_id(s, 2), 7.8, 1.45, 3.55, 6.1); place(shape_by_id(s, 3), 7.8, 2.05, 3.53, 5.4)
CRs = lambda a: v('CR', a)
fill_comment(shape_by_id(s, 3), [
    '≪材料費≫',
    '・梱包資材（段ボール・木材・ドライアイス等）。24/5期は消耗品費で計上していたため材料費は0。',
    '≪労務費≫',
    f'・{mm(CRs("C23"))}→{mm(CRs("E23"))}→{mm(CRs("G23"))}百万円。人員配置の見直しにより効率化。',
    '≪外注費≫',
    f'・{mm(CRs("C33"))}→{mm(CRs("E33"))}→{mm(CRs("G33"))}百万円。24/5期は梱包作業の外注（㈱龍原）、26/5期はDHL向け業務請負の人員が中心。',
    '≪経費≫',
    f'・賃借料（倉庫）{mm(CRs("G39"))}百万円が最大。運賃・消耗品費は24/5期から大きく減少。',
], body=8, head=9, after=2)
set_lead(s, f'26/5期の原価は労務費{mm(CRs("G23"))}・外注費{mm(CRs("G33"))}・材料費{mm(CRs("G14"))}・倉庫賃料{mm(CRs("G39"))}百万円が中心。')

s = T[28]
t, yb = paste(s, 'SGA!B3:L40', 0.34, 1.5, 7.3, 0.62, target=5.75)
place(shape_by_id(s, 2), 7.8, 1.45, 3.55, 6.1); place(shape_by_id(s, 3), 7.8, 2.05, 3.53, 5.4)
SG = lambda a: v('SGA', a)
fill_comment(shape_by_id(s, 3), [
    '≪人件費≫',
    f'・役員報酬は{mm(SG("C6"))}→{mm(SG("E6"))}→{m1(SG("G6"))}百万円に減額。',
    '≪手数料・保険料・賃借料≫',
    f'・手数料{m1(SG("G18"))}百万円、保険料{m1(SG("G21"))}百万円（内容は要確認）、賃借料{m1(SG("G11"))}百万円（26/5期）。',
    '≪減価償却費≫',
    '・26/5期は年間分を期末に一括計上。',
], body=8, head=9, after=2)
set_lead(s, f'販管費は{mm(SG("C40"))}→{mm(SG("E40"))}→{mm(SG("G40"))}百万円で推移。役員報酬の減額により26/5期は減少した。')

# ---------------------------------------------------------------- 月次業績の推移（追加頁）
s = T['13b']
for sh in list(s.shapes):
    if not sh.is_placeholder and sh.shape_id != 5:
        sh._element.getparent().remove(sh._element)
for sh in s.shapes:
    if sh.has_text_frame and sh.text_frame.text == '事業概要':
        set_text(sh, '財務情報詳細')
title(s, '月次業績の推移')
MS = '月次推移'
mons = [v(MS, f'B{r}') for r in range(4, 20)]
sal = [v(MS, f'C{r}') for r in range(4, 20)]; opl = [v(MS, f'D{r}') for r in range(4, 20)]
plus = [mons[i] for i in range(12) if opl[i] > 0]
set_lead(s, f'26/5期の月次売上高は{min(sal[:12]) / 1e6:.0f}～{max(sal[:12]) / 1e6:.0f}百万円で推移。営業損益は'
            f'{"・".join(m[2:].replace("/", "年") + "月" for m in plus)}に営業黒字を計上し、進行期（2026年6～9月）も7月に黒字。')
for k_, (vals_, ttl, col) in enumerate([(sal, '売上高（百万円）', '0B3041'), (opl, '営業損益（百万円）', '0889C9')]):
    cd = CategoryChartData()
    cd.categories = [m[2:] for m in mons]
    cd.add_series(ttl, [round(x / 1e6, 1) for x in vals_])
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.34), Inches(1.55 + k_ * 2.85), Inches(11.0), Inches(2.75), cd)
    ch = gf.chart
    ch.has_title = True; ch.chart_title.text_frame.text = ttl
    for p in ch.chart_title.text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(10); r.font.bold = True; r.font.name = JP
    ch.has_legend = False
    pl = ch.plots[0]; pl.gap_width = 50
    pl.has_data_labels = True
    pl.data_labels.font.size = Pt(8); pl.data_labels.number_format = '0.0;△0.0'; pl.data_labels.number_format_is_linked = False
    pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    ser = pl.series[0]
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = RGBColor.from_string(col)
    ser.invert_if_negative = False
    for i in range(12, len(mons)):
        pt = ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = RGBColor(0x9D, 0xC3, 0xE6)
    ch.value_axis.tick_labels.font.size = Pt(8); ch.category_axis.tick_labels.font.size = Pt(8)
    ch.value_axis.has_major_gridlines = True
    ch.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xE9)
    ch.value_axis.tick_labels.number_format = '0;△0'; ch.value_axis.tick_labels.number_format_is_linked = False
    ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
note(s, 0.34, 7.3, 10.9, ['※総勘定元帳（成田・つくば）の月次集計。2025年6月～2026年5月は26/5期、2026年6月以降（淡色）は進行期で、2026年9月は試算表（6～9月累計）から6～8月を控除して算出。2026年5月の営業損益には年間の減価償却費835千円を含む。'], size=7.5)

# ---------------------------------------------------------------- 30 沿革・34 その他補足
s = T[30]
t, yb = paste(s, '沿革!B3:C17', 0.49, 1.6, 10.71, 0.9, target=5.0)
note(s, 0.49, yb + 0.1, 10.71, ['※出所：履歴事項全部証明書、法人税申告書、固定資産台帳、株式贈与契約書、各契約書。創業の経緯・事業内容の変遷は要確認。'], size=7.5)
set_lead(s, '1990年に有限会社として設立。2024年8月に成田エアポート物流ビジネスセンターへ本店を移転し、同年12月に保税蔵置場の許可を取得して'
            '梱包＋保税の体制を整えた。')
s = T[34]
t, yb = paste(s, 'その他補足!B3:C12', 0.49, 1.6, 10.71, 0.9, target=5.0)
set_lead(s, '取引金融機関・税務・主要契約・人事制度等の補足情報。税務上の繰越欠損金を有している。')

prs.save(OUT)
scrub_doc_props(OUT)                     # 前案件・作成者の痕跡をファイルのプロパティから消す
print('saved', OUT, len(prs.slides))
