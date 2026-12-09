"""ダミーデータ生成スクリプト(全て架空の値。実在の作品・資料とは無関係)。
使い方: python testdata/make_dummy.py  → testdata/ダミーデータ.xlsx を出力"""
import random, sys
from pathlib import Path
import openpyxl

random.seed(20260101)
HDR = ['Reg.No.(B.Code)*', 'Reg.No.(No.)*', '分類', '分類番号', 'シリョウメイ', '資料名', '制作年', '制作年（和暦）',
       '材質・技法', '寸法縦（ｍｍ）', '寸法縦（cm）', '寸法横（ｍｍ）', '寸法横（cm）', '寸法高さ（ｍｍ）', '寸法高さ（cm）',
       '寸法径（ｍｍ）', '寸法径（cm）']
# 資料名(漢字, 読みカナ)。すべて架空の語の組み合わせ
ADJ = [('試験用', 'シケンヨウ'), ('仮設', 'カセツ'), ('見本', 'ミホン'), ('架空', 'カクウ'), ('練習', 'レンシュウ'), ('模擬', 'モギ')]
NOUN = [('灯台', 'トウダイ'), ('積木', 'ツミキ'), ('風車', 'カザグルマ'), ('回廊', 'カイロウ'), ('茶碗', 'チャワン'), ('小舟', 'コブネ'),
        ('標本', 'ヒョウホン'), ('時計', 'トケイ'), ('橋', 'ハシ'), ('庭', 'ニワ')]
CATS = ['洋', '工', '日', '版', '書', '彫']
MATS = {
    '洋': ['キャンバス・油彩', 'キャンバス・アクリル', '紙・油彩'],
    '工': ['鋳金', 'ガラス', '陶磁', '木工'],
    '日': ['紙・墨', '紙・水彩', '紙・着彩'],
    '版': ['紙・銅版', '紙・木版', '紙・リトグラフ'],
    '書': ['紙・墨', '紙・墨書'],
    '彫': ['ブロンズ', '木彫', '石彫'],
}
# 表記ゆれ(検索・あいまい検索・一括変更のテスト用)
VARIANT = {'キャンバス・油彩': ['キャンバス・油彩', 'キャンバス・油彩', 'キャンバス･油彩', 'ｷｬﾝﾊﾞｽ・油彩', 'キャンバス・油彩 ', 'キャンバス　油彩'],
           '紙・墨': ['紙・墨', '紙・墨', '紙墨', '紙・墨 ', '紙・ 墨']}
ERA = [(1868, '明治', 1), (1912, '大正', 1), (1926, '昭和', 1), (1989, '平成', 1)]


def wareki(y):
    for s, n, _ in reversed(ERA):
        if y >= s:
            return f'{n}{y - s + 1}'
    return ''


def cm(mm):
    return round(mm / 10, 1) if mm % 10 else mm // 10


def dim(cat, key):
    """寸法(mm)を返す。key: h=縦 w=横 z=高さ d=径。使わない軸は0。"""
    use = {'洋': 'hw', '日': 'hw', '版': 'hw', '書': 'hw', '工': 'wz', '彫': 'wz'}[cat]
    if key == 'd':
        return 0
    if key not in use:
        return 0
    return random.choice([random.randint(60, 900), random.randint(100, 2400)])


rows = []
N = 320
for i in range(1, N + 1):
    cat = random.choice(CATS)
    a, ar = random.choice(ADJ)
    n, nr = random.choice(NOUN)
    suf = f'{i:03d}' if random.random() < .4 else ''
    title, yomi = f'{a}{n}{suf}', f'{ar}{nr}'
    r = random.random()
    if r < .18:
        year, we = '不詳', ''
    elif r < .26:
        year, we = '', ''
    elif r < .32:
        y = random.randint(1950, 1990)
        year, we = f'{y}-{y + random.randint(1, 6)}', ''
    else:
        y = random.randint(1900, 2005)
        year, we = str(y), wareki(y)
    mat = random.choice(MATS[cat])
    if mat in VARIANT and random.random() < .35:
        mat = random.choice(VARIANT[mat])
    if random.random() < .01:
        mat = ''
    h, w, z, d = dim(cat, 'h'), dim(cat, 'w'), dim(cat, 'z'), 0
    if cat == '工' and random.random() < .3:
        d = random.randint(80, 500)
    row = ['TEST：ダミー資料', f'{i:07d}', cat, str(random.randint(1, 3)), yomi, title, year, we, mat]
    for mmv in (h, w, z, d):
        mms = str(mmv) if not (mmv and random.random() < .06) else ''  # 寸法mm欄の空欄
        cmv = cm(mmv)
        if mmv and random.random() < .06:
            cmv = '#VALUE!'  # 計算エラー値の混入
        row += [mms, cmv]
    if random.random() < .02:
        row[3] = ''
    rows.append(row)

# 先頭付近と途中に完全な空行(Excel行位置のテスト用)
for pos in (40, 41, 200):
    rows.insert(pos, [''] * len(HDR))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Sheet0'
ws.append(HDR)
for r in rows:
    ws.append([None if v == '' else v for v in r])
out = Path(__file__).with_name('ダミーデータ.xlsx')
wb.save(out)
print('wrote', out, len(rows), 'rows')
