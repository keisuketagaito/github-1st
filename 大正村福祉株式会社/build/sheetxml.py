# -*- coding: utf-8 -*-
"""Minimal lxml-based sheet editor that keeps all other parts byte-identical.
- unshares shared formulas (so that individual cells can be edited safely)
- get/set cells (value / formula / inline string), keeping the cell style unless given
"""
import zipfile, re, os
from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as ci, get_column_letter as cl
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
N='{%s}'%NS
def split(ref):
    m=re.match(r'([A-Z]+)(\d+)$',ref); return m.group(1), int(m.group(2))

class Book:
    def __init__(self,path):
        z=zipfile.ZipFile(path); self.infos=z.infolist(); self.blobs={i.filename:z.read(i.filename) for i in self.infos}; z.close()
        wb=etree.fromstring(self.blobs['xl/workbook.xml']); rels=etree.fromstring(self.blobs['xl/_rels/workbook.xml.rels'])
        rid={r.get('Id'):r.get('Target') for r in rels}
        self.paths={}
        for s in wb.find(N+'sheets'):
            t=rid[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
            self.paths[s.get('name')]='xl/'+t.lstrip('/').replace('xl/','')
        self.trees={}; self.changed=False
    def tree(self,sheet):
        p=self.paths[sheet]
        if p not in self.trees:
            self.trees[p]=etree.fromstring(self.blobs[p]); self._unshare(self.trees[p])
        return self.trees[p]
    def _unshare(self,root):
        masters={}
        for c in root.iter(N+'c'):
            f=c.find(N+'f')
            if f is not None and f.get('t')=='shared' and f.text:
                masters[f.get('si')]=(c.get('r'),f.text)
        for c in root.iter(N+'c'):
            f=c.find(N+'f')
            if f is not None and f.get('t')=='shared':
                mref,mf=masters[f.get('si')]
                txt=f.text if f.text else Translator('='+mf,origin=mref).translate_formula(c.get('r'))[1:]
                for a in ('t','si','ref'): f.attrib.pop(a,None)
                f.text=txt
    def _row(self,root,r,create=True):
        sd=root.find(N+'sheetData')
        for row in sd:
            rr=int(row.get('r'))
            if rr==r: return row
            if rr>r:
                if not create: return None
                new=etree.Element(N+'row',r=str(r)); row.addprevious(new); return new
        if not create: return None
        new=etree.SubElement(sd,N+'row',r=str(r)); return new
    def cell(self,sheet,ref,create=False):
        col,r=split(ref); row=self._row(self.tree(sheet),r,create)
        if row is None: return None
        for c in row:
            cc,_=split(c.get('r'))
            if cc==col: return c
            if ci(cc)>ci(col):
                if not create: return None
                new=etree.Element(N+'c',r=ref); c.addprevious(new); return new
        if not create: return None
        return etree.SubElement(row,N+'c',r=ref)
    def get(self,sheet,ref):
        """returns ('f',formula) / ('v',value) / ('s',string-index-or-text) / None"""
        c=self.cell(sheet,ref)
        if c is None: return None
        f=c.find(N+'f')
        if f is not None: return ('f',f.text)
        v=c.find(N+'v'); t=c.get('t')
        if t=='inlineStr': return ('str',''.join(c.itertext()))
        if v is None: return None
        if t=='s': return ('sst',v.text)
        if t in ('str','b','e'): return (t,v.text)
        return ('v',float(v.text) if '.' in v.text or 'E' in v.text else int(v.text))
    def put(self,sheet,ref,raw,style=None):
        """raw: same tuple as get() (or None to clear content but keep style)"""
        c=self.cell(sheet,ref,create=True); s=style if style is not None else c.get('s')
        for ch in list(c): c.remove(ch)
        for a in list(c.attrib):
            if a!='r': del c.attrib[a]
        if s is not None: c.set('s',s)
        self.changed=True
        if raw is None: return
        k,val=raw
        if k=='f': etree.SubElement(c,N+'f').text=val
        elif k=='v': etree.SubElement(c,N+'v').text=repr(val) if isinstance(val,float) else str(val)
        elif k=='sst': c.set('t','s'); etree.SubElement(c,N+'v').text=val
        elif k=='str':
            c.set('t','inlineStr'); is_=etree.SubElement(c,N+'is'); t=etree.SubElement(is_,N+'t'); t.text=val
            t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        elif k in ('b','e'): c.set('t',k); etree.SubElement(c,N+'v').text=val
        else: raise ValueError(k)
    def setv(self,sheet,ref,v,style=None):
        if v is None: self.put(sheet,ref,None,style)
        elif isinstance(v,str) and v.startswith('='): self.put(sheet,ref,('f',v[1:]),style)
        elif isinstance(v,str): self.put(sheet,ref,('str',v),style)
        else: self.put(sheet,ref,('v',v),style)
    def save(self,dst):
        for p,root in self.trees.items():
            self.blobs[p]=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        drop=set()
        if self.changed:
            drop.add('xl/calcChain.xml')
            ct=self.blobs['[Content_Types].xml'].decode(); ct=re.sub(r'<Override PartName="/xl/calcChain\.xml"[^>]*/>','',ct); self.blobs['[Content_Types].xml']=ct.encode()
            rl=self.blobs['xl/_rels/workbook.xml.rels'].decode(); rl=re.sub(r'<Relationship[^>]*Target="calcChain\.xml"[^>]*/>','',rl); self.blobs['xl/_rels/workbook.xml.rels']=rl.encode()
            wb=self.blobs['xl/workbook.xml'].decode()
            wb=re.sub(r'<calcPr([^>]*?)\s*/>',lambda m:'<calcPr%s fullCalcOnLoad="1"/>'%m.group(1).replace(' fullCalcOnLoad="1"',''),wb)
            self.blobs['xl/workbook.xml']=wb.encode()
        tmp=dst+'.tmp'; z=zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED)
        for i in self.infos:
            if i.filename in drop: continue
            zi=zipfile.ZipInfo(i.filename,date_time=i.date_time); zi.compress_type=i.compress_type; zi.external_attr=i.external_attr
            z.writestr(zi,self.blobs[i.filename])
        z.close(); os.replace(tmp,dst)

def shift(book,sheet,rows,col_pairs):
    """col_pairs: list of (target_col, source_col). content of source (translated) goes into target; style of target kept."""
    for r in rows:
        for tgt,src in col_pairs:
            raw=book.get(sheet,f'{src}{r}')
            if raw and raw[0]=='f':
                raw=('f',Translator('='+raw[1],origin=f'{src}{r}').translate_formula(f'{tgt}{r}')[1:])
            if raw is None and book.cell(sheet,f'{tgt}{r}') is None: continue
            book.put(sheet,f'{tgt}{r}',raw)

from openpyxl.formula.tokenizer import Tokenizer, Token
_REF=re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
def shift_formula(formula, delta_for_col, same_sheets):
    """formula without '='. delta_for_col(col_index)->int. Only shifts refs without sheet or with sheet in same_sheets."""
    tok=Tokenizer('='+formula); out=[]
    for t in tok.items:
        v=t.value
        if t.type==Token.OPERAND and t.subtype==Token.RANGE:
            sheet=''; body=v
            if '!' in v:
                sheet,body=v.rsplit('!',1); sname=sheet.strip("'")
                if sname not in same_sheets: out.append(v); continue
                sheet+='!'
            def rep(m):
                d1,c,d2,r=m.groups()
                if d1: return m.group(0)
                return f'{d1}{cl(ci(c)+delta_for_col(ci(c)))}{d2}{r}'
            body=_REF.sub(rep,body); out.append(sheet+body)
        else: out.append(v)
    return ''.join(out)

def shift2(book,sheet,rows,col_pairs,delta_for_col,same_sheets):
    for r in rows:
        for tgt,src in col_pairs:
            raw=book.get(sheet,f'{src}{r}')
            if raw and raw[0]=='f': raw=('f',shift_formula(raw[1],delta_for_col,same_sheets))
            if raw is None and book.cell(sheet,f'{tgt}{r}') is None: continue
            book.put(sheet,f'{tgt}{r}',raw)
