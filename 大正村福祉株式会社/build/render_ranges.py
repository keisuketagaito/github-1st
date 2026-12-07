import sys,re; sys.path.insert(0,'/tmp/claude-0/s/697334700434/scratchpad/work')
from sheetxml import Book,N
from lxml import etree
src,dst=sys.argv[1:3]
R={'BS(最新期込)':'$C$3:$N$78','PL(最新期込)':'$B$2:$L$40','SGA(最新期込)':'$B$2:$L$47'}
b=Book(src)
wb=etree.fromstring(b.blobs['xl/workbook.xml']); ns=N
sheets=wb.find(ns+'sheets'); names=[s.get('name') for s in sheets]
for s in sheets:
    if s.get('name') not in R: s.set('state','hidden')
    else: s.attrib.pop('state',None)
dn=wb.find(ns+'definedNames')
if dn is None: dn=etree.Element(ns+'definedNames'); sheets.addnext(dn)
for d in list(dn):
    if d.get('name')=='_xlnm.Print_Area': dn.remove(d)
for nm,rg in R.items():
    e=etree.SubElement(dn,ns+'definedName',name='_xlnm.Print_Area',localSheetId=str(names.index(nm))); e.text="'%s'!%s"%(nm,rg)
# first visible sheet active
bv=wb.find(ns+'bookViews')
if bv is not None:
    for v in bv: v.set('activeTab',str(names.index('BS(最新期込)'))); v.set('firstSheet',str(names.index('BS(最新期込)')))
b.blobs['xl/workbook.xml']=etree.tostring(wb,xml_declaration=True,encoding='UTF-8',standalone=True)
for nm in R:
    root=b.tree(nm)
    sp=root.find(ns+'sheetPr')
    if sp is None: sp=etree.Element(ns+'sheetPr'); root.insert(0,sp)
    psp=sp.find(ns+'pageSetUpPr')
    if psp is None: psp=etree.SubElement(sp,ns+'pageSetUpPr')
    psp.set('fitToPage','1')
    ps=root.find(ns+'pageSetup')
    if ps is None:
        ps=etree.Element(ns+'pageSetup'); root.find(ns+'pageMargins').addnext(ps)
    for k in list(ps.attrib):
        if k.startswith('{'): del ps.attrib[k]
    ps.set('fitToWidth','1'); ps.set('fitToHeight','1'); ps.set('orientation','landscape'); ps.set('paperSize','9')
    for sv in root.iter(ns+'sheetView'): sv.attrib.pop('tabSelected',None)
    # 余白最小・ヘッダフッタ除去
    pm=root.find(ns+'pageMargins')
    for k in ('left','right','top','bottom','header','footer'): pm.set(k,'0.1')
    hf=root.find(ns+'headerFooter')
    if hf is not None: root.remove(hf)
    for tag in ('rowBreaks','colBreaks'):
        e=root.find(ns+tag)
        if e is not None: root.remove(e)
import openpyxl
vals=openpyxl.load_workbook(src,data_only=True)
def hide(nm,rows):
    root=b.tree(nm)
    for r in rows:
        row=b._row(root,r,True); row.set('hidden','1')
ws=vals['BS(最新期込)']
hide('BS(最新期込)',[r for r in range(6,78) if not (ws[f'C{r}'].value or ws[f'I{r}'].value) or r in (71,72,73,74,75,76)])
ws=vals['PL(最新期込)']
hide('PL(最新期込)',[r for r in range(5,41) if r<=9 or ws[f'A{r}'].value!='*' and r not in (31,32,33,35,36,37)])
ws=vals['SGA(最新期込)']
hide('SGA(最新期込)',[r for r in range(5,47) if ws[f'A{r}'].value!='*' or not ws[f'B{r}'].value])
b.changed=True; b.save(dst)
