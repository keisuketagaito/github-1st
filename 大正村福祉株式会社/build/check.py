import sys; sys.path.insert(0,'/tmp/claude-0/s/697334700434/scratchpad/work')
import oxpatch, openpyxl
w=openpyxl.load_workbook(sys.argv[1],data_only=True)
bs=w['BS(最新期込)']; pl=w['PL(最新期込)']; sg=w['SGA(最新期込)']
print('BS hdr',[bs.cell(5,c).value for c in range(4,9)], [bs[f'R5'].value])
for r in (6,29,30,36,37,42,45,77,78,79,80): print('BS',r,bs.cell(r,3).value,[bs.cell(r,c).value for c in range(4,9)],'|',bs.cell(r,9).value,[bs.cell(r,c).value for c in range(10,15)])
print('mod BS T78',bs['T78'].value,'X77',bs['X77'].value,'X78',bs['X78'].value,'S78',bs['S78'].value)
print('PL hdr',[pl.cell(3,c).value for c in (3,5,7,9,11,18,21,24,27,30)])
for r in (10,11,15,16,17,18,19,20,22,24,25,29,30,31,33,34,35,38,39,40):
    print('PL',r,pl.cell(r,2).value,[pl.cell(r,c).value for c in (3,5,7,9,11)],'| mod',[pl.cell(r,c).value for c in (20,23,26,29,32)],'adj',[pl.cell(r,c).value for c in (19,22,25,28,31)])
print('AC58',pl['AC58'].value)
for r in (5,6,7,8,9,12,17,19,26,47): print('SGA',r,sg.cell(r,2).value,[sg.cell(r,c).value for c in (3,5,7,9,11)],'adj',[sg.cell(r,c).value for c in (19,22,25,28,31)],'ratio',[round(sg.cell(r,c).value,3) if isinstance(sg.cell(r,c).value,float) else sg.cell(r,c).value for c in (4,6,8,10,12)])
for name,cells in (('営業権(EBITDA) ',['D7','D8','D11','D14','D16','D21','D24','D26','D42','D57','H13','H34']),('営業権(JMA)',['D6','H9','D10','D14','D15','D20','I9','J9','K9']),('営業権(年買法)',['D6','D8','H10','I10','J10','K10']),('希望株価計算用｜営業権(JMA)',['H9','D10','D6','D37'])):
    ws=w[name]; print(name,{c:ws[c].value for c in cells})
errs=[]
for ws in w.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value,str) and c.value.startswith('#'): errs.append((ws.title,c.coordinate,c.value))
print(len(errs), errs[:60])
