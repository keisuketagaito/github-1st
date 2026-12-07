# 再計算値（LibreOffice）を元ファイルの書式のまま、指定シートの数式セルにだけ書き戻す
import sys, zipfile; sys.path.insert(0,'/tmp/claude-0/s/697334700434/scratchpad/work')
import oxpatch, openpyxl
from lxml import etree
from sheetxml import Book, N
src,calc,out=sys.argv[1:4]; only=sys.argv[4].split('|')
vals=openpyxl.load_workbook(calc,data_only=True)
b=Book(src); n=0
for name in only:
    root=b.tree(name); ws=vals[name]
    for c in root.iter(N+'c'):
        f=c.find(N+'f')
        if f is None: continue
        for old in c.findall(N+'v'): c.remove(old)
        v=ws[c.get('r')].value; ve=etree.SubElement(c,N+'v')
        if isinstance(v,bool): c.set('t','b'); ve.text='1' if v else '0'
        elif isinstance(v,(int,float)): c.attrib.pop('t',None); ve.text=repr(float(v)) if isinstance(v,float) else str(v)
        elif isinstance(v,str) and v.startswith('#'): c.set('t','e'); ve.text=v
        else: c.set('t','str'); ve.text='' if v is None else str(v)
        n+=1
b.changed=True; b.save(out); print('injected',n)
