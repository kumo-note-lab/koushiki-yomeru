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
        ],
    },
]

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
        wb = xl.Workbooks.Add()
        for sh in SHEETS:
            ws = wb.Worksheets.Add()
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
