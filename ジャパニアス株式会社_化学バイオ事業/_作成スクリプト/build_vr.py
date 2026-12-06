"""ジャパニアス株式会社 化学・バイオ事業（事業譲渡）事業価値評価書（売手向け）を当社テンプレートから作る。

- テンプレート：.claude/skills/ma-deal-docs/assets/vr_template.pptx を複製（白紙から組まない）
- 表はすべて案件マスター（VR→の 承継資産負債／修正PL(事業部)／ネットキャッシュ／年買法／EV EBITDAマルチプル／価格水準、
  財務の 事業部PL／事業部販管費）の範囲を paste_range で貼る。パワポに数字を打たない。
- 事業部門の事業譲渡のため、株式価値ではなく事業価値を算定（承継純資産0＋営業権／EV＋ネットキャッシュ0）。
- 正常収益力は事業所利益（共通費は配賦しない：依頼者方針261125）。調整後EBITDAは企業概要書と一致。
- 年買法・EV/EBITDAは公式どおり3期加重（5：3：2）。非流動性ディスカウントは適用しない（事業そのものの取得のため）。
- 依頼者指示（261206）：希望金額2,000万円となるように作成 → 「希望金額の位置づけ」頁で、
  EV/EBITDA法の下限（3倍）とほぼ同水準であること、直近12か月ベースの年買法では営業権約2.2年分であることを示す。

使い方: MA_WORK=<作業フォルダ> python build_vr.py <案件マスター.xlsx> <出力.pptx>
"""
import os
import sys
REPO = os.environ.get('REPO', os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..')))
sys.path.insert(0, os.path.join(REPO, '.claude', 'skills', 'ma-deal-docs', 'scripts'))
from openpyxl import load_workbook  # noqa: E402
import im_paste as ip  # noqa: E402
from im_builder import delete_slide  # noqa: E402
from vr_builder import (open_vr_template, strip_red_banners, fix_broken_pictures, force_white_headers,  # noqa: E402
                        vr_paste, vr_text, set_range_chart, insert_detail_pages, drop_tables)

MASTER, OUT = sys.argv[1], sys.argv[2]
DATE = '2026年12月●日'            # 提出日に確定
wb = load_workbook(MASTER, data_only=True)
v = lambda sh, a: wb[sh][a].value
m = lambda x: f'{x / 1e6:,.1f}'
K = lambda x: f'{x / 1000:,.0f}' if x >= 0 else f'△{-x / 1000:,.0f}'
Y, EV, NC, PV = '年買法', 'EV EBITDAマルチプル', 'ネットキャッシュ', '価格水準'
EVQ = f"'{EV}'"

prs = open_vr_template()
strip_red_banners(prs)
fix_broken_pictures(prs)
insert_detail_pages(prs, ['希望金額（2,000万円）の位置づけ'], after_title='EV/EBITDAマルチプル法（マーケットアプローチ）による算出')


def title_of(s):
    return next((sh.text_frame.text.strip() for sh in s.shapes if sh.has_text_frame and sh.name.startswith('タイトル')
                 and sh.top < 228600 and sh.text_frame.text.strip()), '')


# 事業部門の事業譲渡で対象事業単独のBSはないため、過去BS・BS補足・修正BS［負債・純資産］の頁は使わない
for t in ('過去BSの推移', 'BS補足［資産］', 'BS補足［負債・純資産］', '修正BS［負債・純資産］'):
    i = next(i for i, s in enumerate(prs.slides) if title_of(s) == t)
    delete_slide(prs, i)
SL = list(prs.slides)
T = {title_of(s): s for s in SL}
sid = ip.shape_by_id
paste = lambda s, ref, x, y, w, target, fs=None: vr_paste(s, wb, ref, x, y, w, target, fs)


def remove(s, *ids):
    for i in ids:
        sh = sid(s, i)
        sh._element.getparent().remove(sh._element)


# ------------------------------------------------------------------ 表紙・はじめに
for sh in SL[0].shapes:
    if sh.has_text_frame:
        t = sh.text_frame.text
        if '御中' in t:
            ip.set_text(sh, 'ジャパニアス株式会社　御中')
        elif '年' in t and '月' in t and len(t) < 20:
            ip.set_text(sh, DATE)
for sh in SL[1].shapes:
    if sh.has_table and len(sh.table.rows) == 2:
        for c, t in enumerate(['株式会社M&A承継機構', '田垣内　啓介', '080-4737-4326', 'tagaito_keisuke@ma-sg.co.jp']):
            ip.set_text(sh.table.cell(1, c), t)
for s in SL:   # B/S の中扉
    for sh in s.shapes:
        if sh.has_text_frame and '財務情報の分析（B/S）' in sh.text_frame.text:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    r.text = r.text.replace('財務情報の分析（B/S）', '承継資産・負債の分析')

# ------------------------------------------------------------------ 採用するアプローチの選定（字幕のみ本件用に）
s = T['採用するアプローチの選定']
ip.set_lead(s, '本件は事業譲渡のため、対象事業の事業価値をコスト・マーケットの2アプローチで算定します')

# ------------------------------------------------------------------ 試算結果
s = T['株式価値の試算結果']
ip.set_text(sid(s, 26), '事業価値の試算結果')
ip.set_text(sid(s, 12), '事業価値試算結果')
t = sid(s, 15).table
for r, txt in enumerate(['ジャパニアス株式会社　化学・バイオ事業（事業譲渡の対象事業）', DATE,
                         '2026年11月30日（2026年11月期末。10・11月は事業部PLの見込値）',
                         '2023年12月1日～2026年11月30日（事業部PLの3期）',
                         'ジャパニアス株式会社が化学・バイオ事業を第三者へ事業譲渡する場合の譲渡対価検討の参考資料とすることを目的に本書は作成されております。']):
    ip.set_text(t.cell(r, 1), txt)
ip.set_text(sid(s, 30), f'{K(v(Y, "K6"))}　～　{K(v(Y, "M6"))}（千円）')
ip.set_text(sid(s, 4), f'{K(v(EV, "K7"))}　～　{K(v(EV, "M7"))}（千円）')
set_range_chart(s, wb)
gf = next(sh for sh in s.shapes if sh.has_chart)
ip.place(gf, 6.9, 3.95, 4.4, 2.45)
ip.place(sid(s, 34), 10.32, 3.78)
ip.note(s, 0.49, 7.07, 10.71, [
    f'※希望金額2,000万円は、コストアプローチの上限（{m(v(Y, "M6"))}百万円）とマーケットアプローチの下限（{m(v(EV, "K7"))}百万円）の間にあり、'
    f'基準EBITDAの{v(PV, "C7"):.1f}倍、直近12か月の税考慮後事業所利益の{v(PV, "C13"):.1f}年分に相当する（「希望金額の位置づけ」参照）。',
    '※事業譲渡のため株式価値ではなく事業価値を算定。承継する資産・負債・現預金・有利子負債はない想定（時価純資産0、ネットキャッシュ0）。'], size=7.5)

# ------------------------------------------------------------------ 承継資産・負債［時価純資産の算定］（修正BS［資産］の枠）
s = T['修正BS［資産］']
ip.set_text(sid(s, 4), '承継資産・負債［時価純資産の算定］')
drop_tables(s)
AL_T = 13
_, yb = paste(s, "'承継資産負債'!B3:F13", 0.37, 1.0, 10.83, 3.2, fs=0.85)
ip.place(sid(s, 14), 0.49, yb + 0.3, 10.71, 2.0)
ip.place(sid(s, 9), 0.75, yb + 0.8, 10.2, 1.4)
vr_text(sid(s, 9), [
    '事業部門の事業譲渡であり、譲渡日までの売掛金・未払給与等の運転資金は売主で精算し、譲受会社へは承継しない想定です。',
    '承継する資産・負債がないため、時価純資産（承継純資産）は0とし、事業価値は営業権（年買法）またはEV（マルチプル法）で決まります。',
    '転籍する従業員の賞与（支給対象期間の経過分）・退職給付（勤続通算）・有給休暇残日数を譲受会社が引継ぐ場合は、事業価値から控除する調整が必要です（要確認）。'], size=10)

# ------------------------------------------------------------------ ネットキャッシュ
s = T['ネットキャッシュの算定']
drop_tables(s)
_, yb = paste(s, f'{NC}!B3:F15', 0.37, 1.1, 10.34, 1.6, fs=0.85)
vr_text(sid(s, 8), [
    '事業譲渡のため、現預金・借入金は譲受会社へ移転しない想定。ネットキャッシュは0として事業価値を算定しました。',
    '賞与・退職給付の未払分を譲受会社が承継する場合はデットライクとして控除します（承継の有無は要確認）。'], size=10)

# ------------------------------------------------------------------ 過去PL・販管費・修正PL
s = T['過去PLの推移']
drop_tables(s)
_, yb = paste(s, '事業部PL!B3:J19', 0.37, 0.95, 10.83, 4.6, fs=0.85)
ip.note(s, 0.49, yb + 0.1, 10.71, [
    '※売主の事業部PL（管理会計）。2026/11期は2025/12〜2026/9の実績に10・11月の見込を加えたもの。対象事業単独の貸借対照表はない。',
    '※事業所利益＝売上総利益－事業部の販管費。売主本社の費用は配賦していない（本社機能は譲渡対象外）。減価償却費の計上はない。'], size=8)
s = T['販管費及び一般管理費の修正']
drop_tables(s)
ST = 34
paste(s, f'事業部販管費!B3:J{ST}', 0.37, 0.78, 11.0, 5.4)
vr_text(sid(s, 8), ['修正なし。役員報酬・オーナー関連費用など、譲渡後に発生しない費用は事業部PLに計上されていない。'], size=8.5)
vr_text(sid(s, 7), ['採用紹介料・広告宣伝費は立上げ期の増員に伴うもので、2026/11期は減少。',
                    '所長人件費（PL欄外、年約8.6百万円）との関係は要確認。'], size=8.5)
s = T['修正PLの算定［正常収益力の集計］']
drop_tables(s)
_, yb = paste(s, "'修正PL(事業部)'!B3:K12", 0.37, 0.95, 10.95, 3.2, fs=0.9)
vr_text(sid(s, 13), [
    '修正額はありません。事業所利益（営業利益）＝EBITDAとし、企業概要書の財務ハイライト（P/L）と一致しています。',
    '2024/11期・2025/11期は立上げ期で、採用紹介料・広告宣伝費の先行により赤字。2026/11期（見込）に黒字化しました。',
    '共通費（売主本社の費用）は配賦していません。事業部PLの欄外に所長人件費の記載があり、計上範囲は要確認です。'], size=9.5)

# ------------------------------------------------------------------ 年買法
s = T['年買法（コストアプローチ）による算出']
remove(s, 6, 24, 26)
paste(s, f'{Y}!B3:C7', 0.49, 1.25, 3.11, 1.65, fs=0.85)
paste(s, f'{Y}!E3:H10', 4.59, 1.25, 6.72, 3.2, fs=0.85)
paste(s, f'{Y}!J3:M6', 0.49, 5.0, 6.78, 1.6, fs=0.85)
ip.set_text(sid(s, 4), '承継純資産')
ip.set_text(sid(s, 18), '想定事業価値')
ip.set_text(sid(s, 8), '・時価純資産は承継資産・負債がない想定のため0')
ip.set_text(sid(s, 20), '・営業利益は過去3年の加重平均（5：3：2）を採用')
ip.set_text(sid(s, 21), '・営業権倍率は国内中小企業M&Aのボリュームゾーンである1～3倍を適用')
ip.place(sid(s, 20), 4.86, 7.11, 2.62, 0.45)

# ------------------------------------------------------------------ EV/EBITDAマルチプル法
s = T['EV/EBITDAマルチプル法（マーケットアプローチ）による算出']
remove(s, 5, 9, 13)
paste(s, f'{EVQ}!B3:C6', 0.49, 1.45, 3.28, 1.4, fs=0.85)
paste(s, f'{EVQ}!E3:H10', 4.28, 1.45, 6.72, 3.2, fs=0.85)
paste(s, f'{EVQ}!J3:M7', 0.49, 4.72, 7.25, 2.05, fs=0.85)
ip.set_text(sid(s, 18), '想定事業価値')
ip.set_text(sid(s, 8), '・EBITDAは過去3年の加重平均を採用（5：3：2）')
ip.set_text(sid(s, 20), '・マルチプル倍率は国内中小企業M&Aの実務水準3～5倍を適用')
ip.set_text(sid(s, 21), '・事業そのものの取得のため非流動性ディスカウントは適用しない')

# ------------------------------------------------------------------ 希望金額の位置づけ（追加頁）
s = T['希望金額（2,000万円）の位置づけ']
ip.set_text(sid(s, 3), '3. Valuation Details')
_, yb = paste(s, f'{PV}!B3:D13', 0.49, 1.05, 10.71, 3.6, fs=1.0)
ip.place(sid(s, 19), 0.49, yb + 0.3, 10.71, 7.2 - yb - 0.3)
ip.place(sid(s, 8), 1.95, yb + 0.42, 9.1, 7.1 - yb - 0.5)
vr_text(sid(s, 8), [
    f'希望金額2,000万円は、EV/EBITDAマルチプル法の下限（EBITDA×3倍：{m(v(PV, "C6"))}百万円）とほぼ同水準で、基準EBITDAの{v(PV, "C7"):.1f}倍に相当します。',
    f'年買法は立上げ期（2024/11期・2025/11期）の赤字を含む3期加重平均のため{m(v(Y, "K6"))}〜{m(v(Y, "M6"))}百万円にとどまりますが、'
    f'黒字化後の直近12か月実績（税考慮後{m(v(PV, "C10"))}百万円）を基準とすると{m(v(PV, "C11"))}〜{m(v(PV, "C12"))}百万円となり、'
    f'希望金額は営業権約{v(PV, "C13"):.1f}年分（ボリュームゾーン1〜3年の中央付近）に相当します。',
    '以上から、希望金額2,000万円は両アプローチの試算結果に照らして妥当な水準と考えます。'], size=10)

for s in prs.slides:   # 中扉・アジェンダの「株式価値の試算」を事業価値に
    for sh in s.shapes:
        if sh.has_text_frame and '株式価値の試算' in sh.text_frame.text:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    r.text = r.text.replace('株式価値の試算', '事業価値の試算')
force_white_headers(prs)
prs.save(OUT)
ip.scrub_doc_props(OUT, title='事業価値評価書')
print('saved', OUT, len(prs.slides))
