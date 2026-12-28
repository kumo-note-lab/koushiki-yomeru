# -*- coding: utf-8 -*-
"""src/*.body.html と kensho/*.json から、公開するページ（index.html・vlookup/index.html）を作る。

式と結果は kensho の記録からだけ入れる。本文に無い id・使わなかった置き場所があれば止まる。
  python -X utf8 build.py
"""
import html
import io
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, 'src')

# (本文, 出力, 根への戻り方, 使う記録)
PAGES = [
    ('index.body.html', 'index.html', './', None),
    ('vlookup.body.html', os.path.join('vlookup', 'index.html'), '../', os.path.join('kensho', 'vlookup.json')),
]


def read(p):
    return io.open(p, encoding='utf-8').read()


def tashikame_vlookup(rec):
    """本文の言い切りが、記録の結果と合っているか。合わなければ本文を直すまで作らない。
    （別の版の Excel で kensho を取り直すと、ここで止まる事がある。その時は本文を結果に合わせて書き直す）"""
    k = {i: v['kekka'] for i, v in rec['shiki'].items()}
    c5 = [c for c in rec['copy'] if c['gyo'] == 5][0]
    joken = [
        ('4つ目を省くと、エラーにならずに違う値が返る', not k['bara_d'].startswith('#') and k['bara_d'] != k['bara_d_false']),
        ('ばらばらの表で B-200 はエラー', k['bara_b'].startswith('#')),
        ('範囲を A 列から始めるとエラー', k['hidari_ng'] == '#N/A'),
        ('89 は 85 と同じ評価で、90 とは違う', k['ten_89'] == k['ten_85'] and k['ten_89'] != k['ten_90']),
        ('結果の出た4つは 69→C・85→B・89→B・90→A', (k['ten_69'], k['ten_85'], k['ten_89'], k['ten_90']) == ('C', 'B', 'B', 'A')),
        ('いちばん小さい点数より小さい値は #N/A', k['ten_minus'] == '#N/A'),
        ('エラーの4つ', (k['na'], k['ref'], k['value'], k['name']) == ('#N/A', '#REF!', '#VALUE!', '#NAME?')),
        ('文字の 200 を数値で探すと #N/A、文字で探すと見つかる', k['moji_suuchi'] == '#N/A' and not k['moji_moji'].startswith('#')),
        ('後ろに空白があると #N/A', k['kuhaku_ng'] == '#N/A'),
        ('列全体を渡しても #SPILL! にならない（古い版）', k['retsu_zentai'] != '#SPILL!'),
        ('XLOOKUP は使えない（古い版）', k['xlookup'] == '#NAME?'),
        ('確かめた製品は 2016（本文に Excel 2016 と書いている）', '2016' in rec['excel'].get('seihin', '')),
        ('* と ? で見つかる', (k['wild_hoshi'], k['wild_hatena']) == ('480', '300')),
        ('$ なしの5行目はエラー、$ ありは出る', c5['nashi'].startswith('#') and not c5['ari'].startswith('#')),
        ('$ なしの5行目の範囲は A5:C9', 'A5:C9' in c5['nashi_shiki']),
    ]
    ng = [n for n, ok in joken if not ok]
    if ng:
        raise SystemExit('本文の言い切りと記録が合わない: ' + ' ／ '.join(ng))
    return len(joken)


def kekka_span(t):
    cls = 'kekka err' if t.startswith('#') else 'kekka'
    return '<span class="%s">%s</span>' % (cls, html.escape(t))


def sheet_table(rows, moji_retsu=()):
    """シートの形の表。1行目は見出し。列は A から。moji_retsu＝文字として入れた列（1始まり。左に寄せる）。"""
    n = max(len(r) for r in rows)
    out = ['<div class="scroll">', '<table class="sheet">', '<thead><tr><th></th>']
    out += ['<th>%s</th>' % chr(ord('A') + i) for i in range(n)]
    out.append('</tr></thead>')
    out.append('<tbody>')
    for i, row in enumerate(rows):
        out.append('<tr><th>%d</th>' % (i + 1))
        for j, v in enumerate(row):
            # 後ろの空白は見えないので、そのまま出さない（表の中身の説明は本文で）
            suuchi = re.fullmatch(r'-?\d+', v) and i > 0 and (j + 1) not in moji_retsu
            cls = ' class="su"' if suuchi else ''
            out.append('<td%s>%s</td>' % (cls, html.escape(v.strip())))
        out.append('</tr>')
    out += ['</tbody>', '</table>', '</div>']
    return '\n'.join(out)


def copy_table(rows):
    out = ['<div class="scroll">', '<table class="hyo">',
           '<thead><tr><th>行</th><th>探すコード</th><th>$ なし</th><th>$ あり</th></tr></thead>', '<tbody>']
    for c in rows:
        out.append('<tr><td>%d</td><td>%s</td><td>%s</td><td>%s</td></tr>' % (
            c['gyo'], html.escape(c['code']), kekka_span(c['nashi']), kekka_span(c['ari'])))
    out += ['</tbody>', '</table>', '</div>']
    return '\n'.join(out)


def hi_ja(s):
    y, m, d = s.split('-')
    return '%d年%d月%d日' % (int(y), int(m), int(d))


def fill(body, rec, root):
    used = set()

    def rep(m):
        key = m.group(1)
        if key == 'root':
            return root
        if rec is None:
            raise SystemExit('記録の無いページに置き場所がある: ' + key)
        kind, _, rest = key.partition(':')
        if kind in ('f', 'r', 't'):
            if rest not in rec['shiki']:
                raise SystemExit('記録に無い id: ' + rest)
            used.add(rest)
            s = rec['shiki'][rest]
            if kind == 'f':
                return html.escape(s['shiki'])
            if kind == 'r':
                return kekka_span(s['kekka'])
            return html.escape(s['kekka'])
        if kind == 'hyo':
            return sheet_table(rec['hyo'][rest], rec.get('moji_retsu', {}).get(rest, ()))
        if key == 'copy':
            return copy_table(rec['copy'])
        if kind == 'c':
            gyo, _, name = rest.partition(':')
            row = [c for c in rec['copy'] if str(c['gyo']) == gyo]
            return html.escape(row[0][name])
        if key == 'hi':
            return hi_ja(rec['hi'])
        if key == 'excel.version':
            return html.escape(rec['excel']['version'])
        if key == 'excel.seihin':
            return html.escape(rec['excel']['seihin'])
        if key == 'excel.build':
            return html.escape(rec['excel']['build'].split('.')[0])
        raise SystemExit('知らない置き場所: ' + key)

    out = re.sub(r'\{\{([^{}]+)\}\}', rep, body)
    return out, used


def main():
    layout = read(os.path.join(SRC, '_layout.html'))
    for src, dst, root, recp in PAGES:
        raw = read(os.path.join(SRC, src))
        title = re.search(r'<!-- title: (.+?) -->', raw).group(1)
        desc = re.search(r'<!-- description: (.+?) -->', raw).group(1)
        body = re.sub(r'<!-- (title|description): .+? -->\n', '', raw)
        rec = json.loads(read(os.path.join(ROOT, recp))) if recp else None
        n_joken = tashikame_vlookup(rec) if rec else 0
        body, used = fill(body, rec, root)
        page = (layout.replace('{{title}}', html.escape(title))
                .replace('{{description}}', html.escape(desc))
                .replace('{{root}}', root)
                .replace('{{body}}', body.strip()))
        if '{{' in page:
            raise SystemExit('埋まっていない置き場所が残っている: ' + dst)
        outp = os.path.join(ROOT, dst)
        os.makedirs(os.path.dirname(outp), exist_ok=True)
        io.open(outp, 'w', encoding='utf-8', newline='\n').write(page)
        n_all = len(rec['shiki']) if rec else 0
        print(dst, len(page), '字', '式の記録 %d のうち本文で使った %d・言い切りの条件 %d 個とも合う' % (n_all, len(used), n_joken) if rec else '')
        if rec:
            nokori = sorted(set(rec['shiki']) - used)
            if nokori:
                print('  本文で使っていない記録:', ', '.join(nokori))


if __name__ == '__main__':
    sys.exit(main())
