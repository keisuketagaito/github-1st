"""顧客先別売り上げ一覧表.xlsx（ピボット：シート2025.5／2026.5／2027.5＝本社分、元帳 tukuba＝つくば事業所分）を
顧客グループ×月（2024年6月～）の円単位に集計する。「60」付きの行は同一顧客の別科目として合算（科目の内容は要確認）。"""
import datetime as dt
from openpyxl import load_workbook

GROUPS = [('航空集配', '航空集配サービス㈱'), ('三徳', '三徳運輸㈱'), ('DHL', 'DHLグローバルフォワーディングジャパン㈱'),
          ('Littelfuse', 'Littelfuseジャパン合同会社'), ('鴻池', '鴻池運輸㈱'), ('国際空港上屋', '国際空港上屋㈱'),
          ('マルシン', 'マルシン商事'), ('宮崎商会', '㈱宮崎商会'), ('ハッピーカーゴ', 'ハッピーカーゴ'),
          ('ホンダ', '㈱ホンダロジスティクス')]
OTHER = 'その他'


def group(name):
    n = str(name)
    for k, g in GROUPS:
        if k in n:
            return g
    return OTHER


def ym(d):
    return (d.year, d.month)


def load(path):
    wb = load_workbook(path, data_only=True)
    out = {}                                           # (group, (y, m)) -> 円
    months = set()
    for sh in ('2025.5', '2026.5', '2027.5'):
        ws = wb[sh]
        hdr = None
        for row in ws.iter_rows(values_only=True):
            cells = list(row)
            if '行ラベル' in cells:
                i0 = cells.index('行ラベル'); hdr = cells; continue
            if hdr is None or cells[i0] in (None, '総計'):
                continue
            for j in range(i0 + 1, len(cells)):
                if isinstance(hdr[j], dt.datetime) and isinstance(cells[j], (int, float)):
                    key = (group(cells[i0]), ym(hdr[j])); months.add(ym(hdr[j]))
                    out[key] = out.get(key, 0) + cells[j]
    ws = wb['元帳 tukuba']                              # つくば事業所（Littelfuse）：総計行（手数料・調整を含む）
    hdr = None
    for row in ws.iter_rows(values_only=True):
        cells = list(row)
        if any(isinstance(c, dt.datetime) for c in cells):
            hdr = cells; continue
        if hdr is not None and cells[0] == '総計':
            for j, h in enumerate(hdr):
                if isinstance(h, dt.datetime) and isinstance(cells[j], (int, float)):
                    key = ('Littelfuseジャパン合同会社', ym(h)); months.add(ym(h))
                    out[key] = out.get(key, 0) + cells[j]
    return out, sorted(months)


if __name__ == '__main__':
    import sys
    d, ms = load(sys.argv[1])
    gs = [g for _, g in GROUPS] + [OTHER]
    fy = lambda g, a, b: sum(d.get((g, m), 0) for m in ms if a <= m <= b)
    print(len(ms), ms[0], ms[-1])
    for g in gs:
        print(f'{g:28s} 25/5 {fy(g,(2024,6),(2025,5))/1e6:7.1f} 26/5 {fy(g,(2025,6),(2026,5))/1e6:7.1f} '
              f'前年6-10 {fy(g,(2025,6),(2025,10))/1e6:6.1f} 今期6-10 {fy(g,(2026,6),(2026,10))/1e6:6.1f}')
    for a, b in (((2024,6),(2025,5)), ((2025,6),(2026,5)), ((2026,6),(2026,9)), ((2025,6),(2025,10)), ((2026,6),(2026,10))):
        print(a, b, sum(fy(g, a, b) for g in gs))
    print('monthly', [round(sum(d.get((g, m), 0) for g in gs)/1e6,2) for m in ms])
