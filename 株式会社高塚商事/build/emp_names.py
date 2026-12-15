import sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1], data_only=True)['従業員']
out = []
for r in range(6, 25):
    n = ws[f'C{r}'].value
    if n:
        parts = str(n).replace('　', ' ').split()
        out.append(''.join(parts)); out.append(parts[0])      # フルネームと姓
print(' '.join(dict.fromkeys(out)))
