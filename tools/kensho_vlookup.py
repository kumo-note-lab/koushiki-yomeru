# -*- coding: utf-8 -*-
"""VLOOKUP のページに載せる式を、手元の Excel で実際に計算して kensho/vlookup.json に残す。

ページの式と結果は、この JSON からだけ入れる（build.py）。手で結果を書かない。
開いているブックには触らない（別の Excel を画面なしで起こし、作ったブックは保存せずに閉じる）。

  python -X utf8 tools/kensho_vlookup.py
"""
import datetime
import io
import json
import os

import winreg

import pythoncom
import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'kensho', 'vlookup.json')

# シートごとの表（左上は A1）と、試す式。式はページにそのまま出る。
SHEETS = [
    {
        'id': 'rei',
        'hyo': [
            ('商品コード', '商品名', '単価'),
            ('A-100', 'りんご', 120),
            ('B-200', 'みかん', 80),
            ('C-300', 'バナナ', 150),
            ('D-400', 'ぶどう', 480),
            ('E-500', 'もも', 300),
        ],
        'cells': {'E1': '探すコード', 'E2': 'C-300'},
        'shiki': [
            ('kihon', '=VLOOKUP(E2,A2:C6,3,FALSE)'),
            ('kihon_mei', '=VLOOKUP(E2,A2:C6,2,FALSE)'),
            ('na', '=VLOOKUP("Z-999",A2:C6,3,FALSE)'),
            ('ref', '=VLOOKUP(E2,A2:C6,4,FALSE)'),
            ('value', '=VLOOKUP(E2,A2:C6,0,FALSE)'),
            ('name', '=VLOOKUP(りんご,B2:C6,2,FALSE)'),
            ('hidari_ng', '=VLOOKUP("みかん",A2:C6,3,FALSE)'),
            ('hidari_ok', '=VLOOKUP("みかん",B2:C6,2,FALSE)'),
            ('wild_hoshi', '=VLOOKUP("ぶ*",B2:C6,2,FALSE)'),
            ('wild_hatena', '=VLOOKUP("も?",B2:C6,2,FALSE)'),
            ('narabi_shoryaku', '=VLOOKUP("D-400",A2:C6,3)'),
            ('retsu_zentai', '=VLOOKUP(A:A,A:C,2,FALSE)'),
            ('xlookup', '=XLOOKUP("B-200",A2:A6,C2:C6)'),
            # 2026-12-29 足した分（E3 は空のまま）
            ('komoji', '=VLOOKUP("c-300",A2:C6,3,FALSE)'),
            ('iferror', '=IFERROR(VLOOKUP("Z-999",A2:C6,3,FALSE),"該当なし")'),
            ('ifna', '=IFNA(VLOOKUP("Z-999",A2:C6,3,FALSE),"該当なし")'),
            ('kara', '=VLOOKUP(E3,A2:C6,3,FALSE)'),
            ('kara_if', '=IF(E3="","",VLOOKUP(E3,A2:C6,3,FALSE))'),
            ('index_match', '=INDEX(A2:A6,MATCH("みかん",B2:B6,0))'),
            ('match_dake', '=MATCH("みかん",B2:B6,0)'),
            ('retsu_match', '=VLOOKUP(E2,A2:C6,MATCH("単価",A1:C1,0),FALSE)'),
            ('zenretsu', '=VLOOKUP(E2,A:C,3,FALSE)'),
            ('kihon_zettai', '=VLOOKUP(E2,$A$2:$C$6,3,FALSE)'),
            ('kihon_0', '=VLOOKUP(E2,A2:C6,3,0)'),
            ('name_kansuu', '=VLOKUP(E2,A2:C6,3,FALSE)'),   # 関数名の打ち間違い
            ('ifna_kara', '=IFNA(VLOOKUP("Z-999",A2:C6,3,FALSE),"")'),
            ('iferror_ref', '=IFERROR(VLOOKUP(E2,A2:C6,4,FALSE),"該当なし")'),
            ('ifna_ref', '=IFNA(VLOOKUP(E2,A2:C6,4,FALSE),"該当なし")'),
        ],
    },
    {
        # * や ? そのものを探す時に、前に ~ を付ける例（A 列は文字列として入れる）
        'id': 'kigou',
        'hyo': [
            ('記号', '読み'),
            ('+', 'プラス'),
            ('*', 'アスタリスク'),
            ('?', 'クエスチョン'),
        ],
        'text_cols': [1],
        'cells': {},
        'shiki': [
            ('tilde_nashi', '=VLOOKUP("*",A2:B4,2,FALSE)'),
            ('tilde_hoshi', '=VLOOKUP("~*",A2:B4,2,FALSE)'),
            ('tilde_hatena', '=VLOOKUP("~?",A2:B4,2,FALSE)'),
        ],
    },
    {
        # 同じコードが2行ある表（最初に見つかった行が返るか）
        'id': 'kasanari',
        'hyo': [
            ('商品コード', '商品名', '単価'),
            ('A-100', 'りんご', 120),
            ('B-200', 'みかん', 80),
            ('A-100', 'りんご（箱）', 1100),
        ],
        'cells': {},
        'shiki': [
            ('kasanari', '=VLOOKUP("A-100",A2:C4,3,FALSE)'),
            ('kasanari_mei', '=VLOOKUP("A-100",A2:C4,2,FALSE)'),
        ],
    },
    {
        # 別のシートに置いた表（シートの名前は「商品」）
        'id': 'master',
        'name': '商品',
        'hyo': [
            ('商品コード', '商品名', '単価'),
            ('A-100', 'りんご', 120),
            ('B-200', 'みかん', 80),
            ('C-300', 'バナナ', 150),
            ('D-400', 'ぶどう', 480),
            ('E-500', 'もも', 300),
        ],
        'cells': {},
        'shiki': [],
    },
    {
        # 名前に空白のあるシート（式の中では ' ' で囲む）
        'id': 'master2',
        'name': '商品 一覧',
        'hyo': [
            ('商品コード', '商品名', '単価'),
            ('A-100', 'りんご', 120),
            ('B-200', 'みかん', 80),
            ('C-300', 'バナナ', 150),
            ('D-400', 'ぶどう', 480),
            ('E-500', 'もも', 300),
        ],
        'cells': {},
        'shiki': [],
    },
    {
        # 「商品」のシートを、別のシートから探す
        'id': 'betsu',
        'name': '注文',
        'hyo': [
            ('注文番号', '商品コード', '数量'),
            (1, 'C-300', 2),
            (2, 'A-100', 5),
        ],
        'cells': {},
        'shiki': [
            ('betsu', '=VLOOKUP(B2,商品!$A$2:$C$6,3,FALSE)'),
            ('betsu_mei', '=VLOOKUP(B2,商品!$A$2:$C$6,2,FALSE)'),
            ('betsu_kuhaku', "=VLOOKUP(B2,'商品 一覧'!$A$2:$C$6,3,FALSE)"),
        ],
    },
    {
        'id': 'bara',
        'hyo': [
            ('商品コード', '商品名', '単価'),
            ('C-300', 'バナナ', 150),
            ('A-100', 'りんご', 120),
            ('E-500', 'もも', 300),
            ('B-200', 'みかん', 80),
            ('D-400', 'ぶどう', 480),
        ],
        'cells': {},
        'shiki': [
            ('bara_d', '=VLOOKUP("D-400",A2:C6,3)'),
            ('bara_b', '=VLOOKUP("B-200",A2:C6,3)'),
            ('bara_d_true', '=VLOOKUP("D-400",A2:C6,3,TRUE)'),
            ('bara_d_false', '=VLOOKUP("D-400",A2:C6,3,FALSE)'),
            ('bara_b_false', '=VLOOKUP("B-200",A2:C6,3,FALSE)'),
        ],
    },
    {
        'id': 'ten',
        'hyo': [
            ('点数', '評価'),
            (0, 'C'),
            (70, 'B'),
            (90, 'A'),
        ],
        'cells': {},
        'shiki': [
            ('ten_69', '=VLOOKUP(69,A2:B4,2,TRUE)'),
            ('ten_85', '=VLOOKUP(85,A2:B4,2,TRUE)'),
            ('ten_89', '=VLOOKUP(89,A2:B4,2,TRUE)'),
            ('ten_90', '=VLOOKUP(90,A2:B4,2,TRUE)'),
            ('ten_100', '=VLOOKUP(100,A2:B4,2,TRUE)'),
            ('ten_minus', '=VLOOKUP(-5,A2:B4,2,TRUE)'),
            ('ten_85_false', '=VLOOKUP(85,A2:B4,2,FALSE)'),
            ('ten_89_1', '=VLOOKUP(89,A2:B4,2,1)'),
        ],
    },
    {
        'id': 'moji',
        'hyo': [
            ('社員番号', '名前'),
            ('100', '佐藤'),
            ('200', '鈴木'),
            ('300', '高橋'),
        ],
        'text_cols': [1],   # A 列を文字列として入れる
        'cells': {},
        'shiki': [
            ('moji_suuchi', '=VLOOKUP(200,A2:B4,2,FALSE)'),
            ('moji_moji', '=VLOOKUP("200",A2:B4,2,FALSE)'),
            ('moji_naoshi', '=VLOOKUP(200&"",A2:B4,2,FALSE)'),
        ],
    },
    {
        'id': 'kuhaku',
        'hyo': [
            ('商品名', '単価'),
            ('りんご ', 120),   # 後ろに空白が1つ
            ('みかん', 80),
        ],
        'cells': {},
        'shiki': [
            ('kuhaku_ng', '=VLOOKUP("りんご",A2:B3,2,FALSE)'),
            ('kuhaku_ok', '=VLOOKUP("みかん",A2:B3,2,FALSE)'),
            ('kuhaku_len', '=LEN(A2)'),
            ('kuhaku_len_ok', '=LEN(A3)'),
            ('kuhaku_trim', '=LEN(TRIM(A2))'),
        ],
    },
    {
        # 上の表の A2 から、後ろの空白を消した後
        'id': 'kuhaku_ato',
        'hyo': [
            ('商品名', '単価'),
            ('りんご', 120),
            ('みかん', 80),
        ],
        'cells': {},
        'shiki': [
            ('kuhaku_naoshi', '=VLOOKUP("りんご",A2:B3,2,FALSE)'),
        ],
    },
]

# 表の途中に列を足した時に、列番号がずれる例。C 列の前に「産地」の列を足す。
SONYU = {
    'hyo': SHEETS[0]['hyo'],
    'shiki': '=VLOOKUP("C-300",A2:C6,3,FALSE)',
    'retsu': ('産地', '青森', '愛媛', 'フィリピン', '山梨', '福島'),
    'naoshi': '=VLOOKUP("C-300",A2:D6,4,FALSE)',
}

# ページの最初に見せる画面。表の右（E・F 列）に、コードを入れるセルと数式のセルを置く。
GAMEN = {
    'hyo': SHEETS[0]['hyo'],
    'cells': {'E1': '商品コード', 'F1': '単価', 'E2': 'C-300'},
    'shiki_cell': 'F2',
    'shiki': '=VLOOKUP(E2,A2:C6,3,FALSE)',
    'ate': ['E2', 'F2'],   # 色を付けて見せるセル
}

# 公式ヘルプを読んだ日（式を計算した日とは別に持つ。読み直したら、ここを直す）
# 2026-12-29：日本語版と英語版を取り直して読んだ（ページの更新日の表示は 2026-12-14）
YONDA_HI = '2026-12-29'

# 下へコピーした時に範囲がずれる例。E2:E5 のコードを、F 列（$ なし）と G 列（$ あり）で探す。
COPY = {
    'hyo': SHEETS[0]['hyo'],
    'codes': ['A-100', 'C-300', 'E-500', 'A-100'],
    'nashi': '=VLOOKUP(E2,A2:C6,3,FALSE)',
    'ari': '=VLOOKUP(E2,$A$2:$C$6,3,FALSE)',
}


def seihin():
    """入っている Office の製品名（Windows の登録情報の表示名）。読めなければ空。"""
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Microsoft\Office\ClickToRun\Configuration') as k:
            pid = winreg.QueryValueEx(k, 'ProductReleaseIds')[0].split(',')[0]
        base = r'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, base) as u:
            for i in range(winreg.QueryInfoKey(u)[0]):
                name = winreg.EnumKey(u, i)
                if name.startswith(pid + ' - '):
                    with winreg.OpenKey(u, name) as s:
                        return winreg.QueryValueEx(s, 'DisplayName')[0].rsplit(' - ', 1)[0]
    except OSError:
        pass
    return ''


def put(ws, rows, text_cols=()):
    for c in text_cols:
        ws.Range(ws.Cells(1, c), ws.Cells(len(rows), c)).NumberFormat = '@'
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            ws.Cells(1 + r, 1 + c).Value = v


def main():
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx('Excel.Application')
    res = {'shiki': {}, 'copy': [], 'hyo': {}, 'moji_retsu': {}}
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        res['excel'] = {'version': str(xl.Version), 'build': str(xl.Build), 'seihin': seihin()}
        res['hi'] = datetime.date.today().isoformat()
        res['yonda_hi'] = YONDA_HI
        wb = xl.Workbooks.Add()
        for sh in SHEETS:
            ws = wb.Worksheets.Add()
            if sh.get('name'):
                ws.Name = sh['name']
            put(ws, sh['hyo'], sh.get('text_cols', ()))
            for k, v in sh['cells'].items():
                ws.Range(k).Value = v
            res['hyo'][sh['id']] = [list(map(str, row)) for row in sh['hyo']]
            res['moji_retsu'][sh['id']] = list(sh.get('text_cols', ()))
            for i, (sid, f) in enumerate(sh['shiki']):
                rg = ws.Cells(20 + i, 10)   # 式を置く場所（表の外。J20 から下）
                rg.Formula = f
                xl.Calculate()
                if sid in res['shiki']:
                    raise SystemExit('id が重なった: ' + sid)
                res['shiki'][sid] = {'sheet': sh['id'], 'shiki': f, 'kekka': str(rg.Text), 'modori': str(rg.Formula)}
        ws = wb.Worksheets.Add()
        put(ws, COPY['hyo'])
        ws.Range('E1').Value = '探すコード'
        for i, k in enumerate(COPY['codes']):
            ws.Cells(2 + i, 5).Value = k
        ws.Range('F2').Formula = COPY['nashi']
        ws.Range('F2').Copy(ws.Range('F3:F5'))
        ws.Range('G2').Formula = COPY['ari']
        ws.Range('G2').Copy(ws.Range('G3:G5'))
        xl.CutCopyMode = False
        xl.Calculate()
        for r in range(2, 6):
            res['copy'].append({
                'gyo': r, 'code': str(ws.Cells(r, 5).Text),
                'nashi_shiki': str(ws.Cells(r, 6).Formula), 'nashi': str(ws.Cells(r, 6).Text),
                'ari_shiki': str(ws.Cells(r, 7).Formula), 'ari': str(ws.Cells(r, 7).Text),
            })
        # 列を足す前と後（式は F2 に置く。C 列の前に列を足すと、式は G2 に動く）
        ws = wb.Worksheets.Add()
        put(ws, SONYU['hyo'])
        ws.Range('F2').Formula = SONYU['shiki']
        xl.Calculate()
        res['shiki']['sonyu_mae'] = {'sheet': 'sonyu', 'shiki': SONYU['shiki'],
                                     'kekka': str(ws.Range('F2').Text), 'modori': str(ws.Range('F2').Formula)}
        ws.Columns(3).Insert()
        for r, v in enumerate(SONYU['retsu']):
            ws.Cells(1 + r, 3).Value = v
        xl.Calculate()
        res['shiki']['sonyu_ato'] = {'sheet': 'sonyu', 'shiki': str(ws.Range('G2').Formula),
                                     'kekka': str(ws.Range('G2').Text), 'modori': str(ws.Range('G2').Formula)}
        res['hyo']['sonyu_ato'] = [[str(ws.Cells(1 + r, 1 + c).Text) for c in range(4)] for r in range(len(SONYU['hyo']))]
        res['moji_retsu']['sonyu_ato'] = []
        # 列を足した後に、列番号を 4 に直した式
        ws.Range('H2').Formula = SONYU['naoshi']
        xl.Calculate()
        res['shiki']['sonyu_naoshi'] = {'sheet': 'sonyu', 'shiki': SONYU['naoshi'],
                                        'kekka': str(ws.Range('H2').Text), 'modori': str(ws.Range('H2').Formula)}
        # 最初に見せる画面（A1:F6 を、Excel に出ている文字のまま写す）
        ws = wb.Worksheets.Add()
        put(ws, GAMEN['hyo'])
        for k, v in GAMEN['cells'].items():
            ws.Range(k).Value = v
        ws.Range(GAMEN['shiki_cell']).Formula = GAMEN['shiki']
        xl.Calculate()
        res['shiki']['gamen'] = {'sheet': 'gamen', 'shiki': GAMEN['shiki'],
                                 'kekka': str(ws.Range(GAMEN['shiki_cell']).Text),
                                 'modori': str(ws.Range(GAMEN['shiki_cell']).Formula)}
        res['hyo']['gamen'] = [[str(ws.Cells(1 + r, 1 + c).Text) for c in range(6)] for r in range(len(GAMEN['hyo']))]
        res['moji_retsu']['gamen'] = []
        res['ate'] = {'gamen': list(GAMEN['ate'])}
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
        pythoncom.CoUninitialize()
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    io.open(OUT, 'w', encoding='utf-8', newline='\n').write(json.dumps(res, ensure_ascii=False, indent=1) + '\n')
    print('Excel', res['excel'], res['hi'])
    for k, v in res['shiki'].items():
        same = '' if v['shiki'] == v['modori'] else '   ※Excel が直した式: ' + v['modori']
        print(k.ljust(16), v['shiki'].ljust(38), '→', v['kekka'] + same)
    for c in res['copy']:
        print('copy', c)


if __name__ == '__main__':
    main()
