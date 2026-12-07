# -*- coding: utf-8 -*-
"""企業概要書（生活介護中部）v12 → v13：第22期（2026年6月期）決算の反映。数値はすべて評価Excel v5（再計算済み）から読む。"""
import sys, copy
sys.path.insert(0,'/tmp/claude-0/s/697334700434/scratchpad/work'); sys.path.insert(0,'/home/user/github-1st/.claude/skills/ma-deal-docs/scripts')
import oxpatch, openpyxl
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx_table import insert_rows_after
SRC,XL,DST,IMG=sys.argv[1:5]
w=openpyxl.load_workbook(XL,data_only=True)
PL,SG,BS=w['PL(最新期込)'],w['SGA(最新期込)'],w['BS(最新期込)']
K=lambda v:round(v/1000)
def fmt(v,neg='△',zero='-'):
    if v is None or round(v/1000)==0: return zero
    n=round(v/1000); return (neg if n<0 else '')+f'{abs(n):,}'
prs=Presentation(SRC)
def S(n): return prs.slides[n-1]
def shp(n,name,i=0):
    return [s for s in S(n).shapes if s.name==name][i]
def set_para(para,text):
    runs=para.runs
    if not runs: para.add_run(); runs=para.runs
    runs[0].text=text
    for r in runs[1:]: r._r.getparent().remove(r._r)
def set_cell(cell,lines):
    if isinstance(lines,str): lines=[lines]
    ps=cell.text_frame.paragraphs
    while len(ps)<len(lines):
        ps[-1]._p.addnext(copy.deepcopy(ps[-1]._p)); ps=cell.text_frame.paragraphs
    for p_,t in zip(ps,lines): set_para(p_,t)
    for p_ in ps[len(lines):]: p_._p.getparent().remove(p_._p)
def insert_para_after(para,text):
    new=copy.deepcopy(para._p); para._p.addnext(new)
    from pptx.text.text import _Paragraph
    np_=_Paragraph(new,para._parent); set_para(np_,text); return np_

# ---- 期の列：book C,E,G,I,K = 2022..2026 ／ 修正 adj S,V,Y,AB,AE
yrs={2022:('C','S'),2023:('E','V'),2024:('G','Y'),2025:('I','AB'),2026:('K','AE')}
def v(ws,c,r): x=ws[f'{c}{r}'].value; return x if isinstance(x,(int,float)) else 0
def pl_row(y):
    bc,ac=yrs[y]; prev=yrs[y-1][0]
    sales=v(PL,bc,10); op=v(PL,bc,18); dep=v(SG,bc,17)
    adj=lambda r: -v(SG,ac,r)
    d=v(PL,ac,18)
    return dict(sales=sales,yoy=sales/v(PL,prev,10),gp=v(PL,bc,16),op=op,ord=v(PL,bc,29),pre=v(PL,bc,38),dep=dep,
                ebitda=op+dep,D=d,yak=adj(6),hou=adj(9),shin=adj(7),fee=adj(29)+adj(26),ins=adj(19),oth=adj(18)+adj(32)+adj(33),adj=op+dep+d)
R={y:pl_row(y) for y in (2023,2024,2025,2026)}
for y in R: assert abs(R[y]['D']-sum(R[y][k] for k in ('yak','hou','shin','fee','ins','oth')))<1, y
E26,E25=K(R[2026]['adj']),K(R[2025]['adj'])
print('調整後EBITDA',{y:K(R[y]['adj']) for y in R})

# ===== S5 会社概要 =====
t=[s for s in S(5).shapes if s.has_table][0].table
for row in t.rows:
    if row.cells[0].text=='売上推移':
        set_cell(row.cells[1],[f"25/6月期：{K(R[2025]['sales']):,}千円（調整後EBITDA {E25:,}千円）",
                               f"26/6月期：{K(R[2026]['sales']):,}千円（調整後EBITDA {E26:,}千円）"])
    if row.cells[0].text=='従業員数':
        set_cell(row.cells[1],'78名（常勤役員4名・正社員13名・パート61名／26年6月末）')

# ===== S7 財務ハイライト（PL） =====
t=[s for s in S(7).shapes if s.has_table][0].table
keys={1:'sales',2:'yoy',3:'gp',5:'op',7:'ord',9:'pre',11:'dep',12:'ebitda',14:'D',16:'yak',17:'hou',18:'shin',19:'fee',20:'ins',21:'oth',23:'adj'}
for j,y in enumerate((2023,2024,2025,2026)):
    set_cell(t.cell(0,2+j),f'{y}/6期')
    for r,k in keys.items():
        val=R[y][k]
        set_cell(t.cell(r,2+j), f'{val*100:.1f}%' if k=='yoy' else fmt(val))
d=R[2026]; sal_up=v(SG,'K',8)-v(SG,'I',8); yak_up=v(SG,'K',6)-v(SG,'I',6)
lead=shp(7,'object 8').text_frame.paragraphs[0]
set_para(lead,f"26/6月期は売上高{K(d['sales']):,}千円と過去最高を更新。人員体制の強化等により調整後EBITDAは{E26:,}千円となったが、売上高比{d['adj']/d['sales']*100:.1f}%の高い収益性を維持。")
tf=shp(7,'object 10').text_frame; ps=tf.paragraphs
set_para(ps[1],'24/6月期・25/6月期：グループホームの入居者数が軌道に乗り、増収増益にて着地。')
insert_para_after(ps[1],f"26/6月期：増収（前期比+{(d['yoy']-1)*100:.1f}%）。従事員数の増加（月平均約67名→約75名）に伴い給与手当が{K(sal_up):,}千円、役員報酬が{K(yak_up):,}千円増加し、営業減益。")
ps=tf.paragraphs
set_para(ps[4],'■売上高の内訳')
for p_ in ps:
    if p_.text.startswith('支払報酬・支払手数料'):
        set_para(p_,'支払報酬・支払手数料：補助金申請の手数料、不動産購入の際の仲介手数料。一過性に発生する費用のため、控除して評価（26/6月期の支払手数料の内容は要確認）。')
    if p_.text.startswith('＊'):
        insert_para_after(p_,'＊26/6月期の雑収入には補助金5,475千円を含む（営業外のためEBITDA対象外）。')
for p_ in [q for q in tf.paragraphs if not q.text.strip()]:
    p_._p.getparent().remove(p_._p)
for p_ in tf.paragraphs:
    if p_.text.startswith('■') and not p_.text.startswith('■売上高') : p_.space_before=Pt(6)
for p_ in tf.paragraphs:
    for r in p_.runs: r.font.size=Pt(9)

# ===== S8 財務ハイライト（BS） =====
b=lambda r,c='H':v(BS,c,r); n=lambda r:v(BS,'N',r)
cur_oth=b(6+0) - b(7)-b(8)-b(11)
fix_oth=b(29)-b(36)-b(31)-b(57)
L=[('2026/6月期',None),('流動資産',b(6)),('　　現金及び預金',b(7)),('　　売掛金',b(8)),('　　未収入金等',cur_oth),('　　貸倒引当金',b(11)),
   ('　',None),('固定資産',b(29)),('　　土地',b(36)),('　　建物',b(31)),('　　保険積立金',b(57)),('　　その他',fix_oth),('資産合計',b(78))]
Rt=[(None,None),('流動負債',n(6)),('　　未払費用',n(8)),('　　その他',n(6)-n(8)),('固定負債',n(29)),('　　個人借入金',n(32)),('　　長期借入金',n(30)),
    ('　　受入保証金',n(31)),('負債合計',n(42)),('　　資本金',n(47)),('　　利益剰余金',n(54)),('純資産合計',n(77)),('負債・純資産合計',n(78))]
assert abs(b(78)-n(78))<1
t=[s for s in S(8).shapes if s.has_table][0].table
for i,((ll,lv),(rl,rv)) in enumerate(zip(L,Rt)):
    if i==0: set_cell(t.cell(0,0),ll); continue
    set_cell(t.cell(i,0),ll); set_cell(t.cell(i,1),'　' if lv is None else fmt(lv))
    set_cell(t.cell(i,3),rl); set_cell(t.cell(i,4),fmt(rv))
eq=n(77)/n(78)
set_para(shp(8,'object 8').text_frame.paragraphs[0],f'毎期着実に利益を蓄積した結果、自己資本比率約{round(eq*100)}％と健全な財務体質を築いている。本件実行時には個人借入金の処理を行う。')
tf=shp(8,'object 10').text_frame; ps=tf.paragraphs
set_para(ps[4],'　事業用不動産（※一部収益用不動産あり）')
ps[4].line_spacing=1.0
np4=insert_para_after(ps[4],f'　固定資産のその他に建設仮勘定{K(b(37)):,}千円を含む（新拠点「花水木」関連と推察・要確認）')
set_para(ps[11],'　役員借入金（齋藤英臣様）：61,114千円')
set_para(ps[12],'　役員借入金（池田広史様）：  1,026千円')
set_para(ps[16],'　金融機関（碧海信用金庫）：44,649千円')
insert_para_after(ps[16],'　（2口：28,215千円・16,434千円）')
for p_ in tf.paragraphs:
    for r in p_.runs: r.font.size=Pt(10)

# ===== S11・S12 =====
for p_ in shp(11,'object 16').text_frame.paragraphs:
    if '75％超' in p_.text: set_para(p_,p_.text.replace('75％超','70％超'))
o=shp(12,'object 21',1) if '個人借入金' in shp(12,'object 21',1).text_frame.text else shp(12,'object 21',0)
for sh in S(12).shapes:
    if sh.has_text_frame and '個人借入金の返済' in sh.text_frame.text:
        for p_ in sh.text_frame.paragraphs:
            if '個人借入金' in p_.text: set_para(p_,f'・個人借入金の返済（{K(n(32)):,}千円）')

# ===== S25 役員報酬 =====
t=[s for s in S(25).shapes if s.has_table and s.name=='表 10'][0].table
set_cell(t.cell(0,3),['26/6月期の役員報酬','（単位：千円）'])
pay={'齋藤 英臣':'19,600','齋藤 淳寿':'3,000','齋藤 美香':'3,600','池田 広史':'600','本多 由利香':'-'}
for r in range(1,len(t.rows)):
    nm=t.cell(r,1).text
    if nm in pay: set_cell(t.cell(r,3),pay[nm])
    if nm=='齋藤 淳寿':
        set_cell(t.cell(r,5),['現場サポート（トラブル対処）','※内訳書上は取締役（代表就任時期は要確認）。役員報酬は月額50万円と聴取。'])
assert sum(int(x.replace(',','')) for x in pay.values() if x!='-')==round(v(SG,'K',6)/1000)

# ===== S34 土地保有一覧：2025年9月取得の土地を追加、簿価を2026/6へ =====
gt=[s for s in S(34).shapes if s.has_table][0]; t=gt.table
nr=len(t.rows)  # 末尾2行＝合計・評価差益
insert_rows_after(t,nr-3,1,nr-3)
row=nr-2
vals=['花水木（新拠点）','岡崎市福岡町字久後13番1','要確認','153.99','要確認','-','18,907,000','']
for j,x in enumerate(vals): set_cell(t.cell(row,j),x)
tot_eval=sum(int(t.cell(r,6).text.replace(',','')) for r in range(1,row+1))
book=int(round(b(36)))
set_cell(t.cell(row+1,6),f'{tot_eval:,}'); set_cell(t.cell(row+1,7),f'{book:,}'); set_cell(t.cell(1,7),f'{book:,}')
set_cell(t.cell(row+2,7),f'{tot_eval-book:,}')
set_cell(t.cell(row+2,0),'※農地転用許可はあり、地目変更未済　※花水木は取得価額で仮置き（評価額は要確認）')
t.cell(1,7)._tc.set('rowSpan',str(row)); t.cell(row,7)._tc.set('vMerge','1')
for r_ in range(len(t.rows)):
    if t.rows[r_].height==294251 and '\n' not in t.cell(r_,0).text: t.rows[r_].height=214558
set_cell(t.cell(0,7),['簿価（円）','26/6期末'])
gt.top=Emu(1640000)
from pptx.oxml.ns import qn
for r_ in range(1,len(t.rows)):
    for c_ in range(len(t.columns)):
        tcPr=t.cell(r_,c_)._tc.get_or_add_tcPr(); tcPr.set('marT','9000'); tcPr.set('marB','9000')
    if t.rows[r_].height<=214558: t.rows[r_].height=195000
tf=shp(34,'object 8').text_frame
set_para(tf.paragraphs[1],f'固定資産課税評価を70％で割り戻したベースで時価換算した結果、約{round((tot_eval-book)/1e6)*1000:,}千円の含み益が存在。')
print('land eval',tot_eval,'book',book,'gain',tot_eval-book)

# ===== S35-37 固定資産一覧：時点を明記 =====
for i in (35,36,37):
    u=shp(i,'正方形/長方形 7')
    tb=S(i).shapes.add_textbox(Emu(4700000),u.top,Emu(3050000),u.height)
    tb.text_frame.text='※期末帳簿価額は2023年6月期末時点'
    r=tb.text_frame.paragraphs[0].runs[0]; r.font.size=Pt(8)
    from pptx.enum.text import PP_ALIGN
    tb.text_frame.paragraphs[0].alignment=PP_ALIGN.RIGHT

# ===== S39-41 五期比較：画像差し替え =====
from PIL import Image
for i,img in zip((39,40,41),('c1','c2','c3')):
    pic=[s for s in S(i).shapes if s.shape_type==13][0]
    fn=f'{IMG}/{img}.png'; W,H=Image.open(fn).size
    wid=pic.width; hei=int(wid*H/W); maxh=int(6858000*0.80)-pic.top
    if hei>maxh: hei=maxh; wid=int(hei*W/H)
    left=int((9144000-wid)/2)
    new=S(i).shapes.add_picture(fn,left,pic.top,wid,hei)
    pic._element.addprevious(new._element); pic._element.getparent().remove(pic._element)

prs.save(DST); print('saved',DST)
