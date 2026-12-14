"""総勘定元帳CSV（cp932）を読み、科目別・摘要（相手先）別に集計する"""
import csv, io, re, sys
from collections import defaultdict

NAMES = [  # 摘要のキーワード → 正式名称（案件マスターの取引先・仕入先・外注先の表記に合わせる）
    ('三徳', '三徳運輸㈱'), ('航空集配', '航空集配サービス㈱'), ('DHL', 'DHLグローバルフォワーディングジャパン㈱'),
    ('ＤＨＬ', 'DHLグローバルフォワーディングジャパン㈱'), ('Littelfuse', 'Littelfuseジャパン合同会社'), ('リテル', 'Littelfuseジャパン合同会社'),
    ('鴻池', '鴻池運輸㈱'), ('国際空港上屋', '国際空港上屋㈱'), ('マルシン', 'マルシン商事'), ('宮崎商会', '㈲宮崎商会'),
    ('ハッピーカーゴ', 'ハッピーカーゴ'), ('ホンダ', '㈱ホンダロジスティクス'), ('山田ダンボール', '山田ダンボール㈱'),
    ('ユーエム', '㈱ユーエムパッケージ'), ('成田ドライアイス', '成田ドライアイス㈱'), ('UNパック', 'UNパック・ジャパン㈱'),
    ('ＵＮパック', 'UNパック・ジャパン㈱'), ('山一', '山一産業'), ('トヨタ', 'トヨタL&F'), ('タニックス', 'タニックス'),
    ('グローバル人材', 'グローバル人材バンク合同会社'), ('ベルパック', '㈲ベルパック'), ('印東', '印東木材㈱'),
    ('アイポート', '㈱アイ・ポート（アイプラス）'), ('アイ・ポート', '㈱アイ・ポート（アイプラス）'), ('花岡', '花岡（個人）'),
    ('龍原', '㈱龍原'), ('ユアーズ', 'ユアーズジャパン㈱'), ('ベストサービス', '㈱ベストサービス'),
    ('コイケ', '㈱コイケ'), ('国際ｴｷｽﾌﾟﾚｽ', '国際エキスプレス'), ('国際エキスプレス', '国際エキスプレス'), ('アイ・シー・エス', 'アイ・シー・エス'),
]


def norm(desc):
    for kw, nm in NAMES:
        if kw in desc:
            return nm
    return desc.strip()


def rows(path):
    txt = open(path, 'rb').read().decode('cp932', errors='replace')
    acc = None
    for r in csv.reader(io.StringIO(txt)):
        if not r:
            continue
        if r[0].strip():
            acc = r[0].split()[0]
            continue
        if len(r) < 11 or not re.match(r'[RH]\d\d/\d\d/\d\d', r[3] or ''):
            continue
        dr = float(r[9] or 0); cr = float(r[10] or 0)
        yield acc, r[3], r[4], r[6], dr, cr


def agg(paths, accounts, side='cr', exclude_counter=('1151',)):
    out = defaultdict(float)
    for p in paths:
        for acc, d, ctr, desc, dr, cr in rows(p):
            if acc in accounts and ctr not in exclude_counter:
                out[norm(desc)] += (cr - dr) if side == 'cr' else (dr - cr)
    return dict(sorted(out.items(), key=lambda kv: -kv[1]))


if __name__ == '__main__':
    import json
    print(json.dumps(agg(sys.argv[2:], set(sys.argv[1].split(','))), ensure_ascii=False, indent=0)[:3000])
