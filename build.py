# -*- coding: utf-8 -*-
"""src/*.body.html と kensho/*.json から、公開するページ（index.html・vlookup/index.html）を作る。

式と結果は kensho の記録からだけ入れる。本文に無い id・使わなかった置き場所があれば止まる。
作ったページの文は tools/hyoki_check.py で README の「文の決まり」と照らし、合わない所があれば止まる。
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
sys.path.insert(0, os.path.join(ROOT, 'tools'))
import hyoki_check  # noqa: E402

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
    f = {i: v['shiki'] for i, v in rec['shiki'].items()}
    hyo = rec['hyo']
    c2 = [c for c in rec['copy'] if c['gyo'] == 2][0]
    c5 = [c for c in rec['copy'] if c['gyo'] == 5][0]

    def tanka(hid, code):
        """表の中の、その商品コードの単価（最初に出てくる行）。"""
        return [r[2] for r in hyo[hid][1:] if r[0] == code][0]

    joken = [
        # 2026-12-25 からの条件（式は変えていない）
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
        # 2026-12-29 に本文へ足した言い切りの分
        ('最初の画面は E2 が C-300、F2 が 150（表に出ている文字と式の結果が同じ）',
         hyo['gamen'][1][4] == 'C-300' and hyo['gamen'][1][5] == k['gamen'] == '150'),
        ('E2 を書き換えると結果も変わる（同じ式で、A-100 なら 120）',
         c2['nashi_shiki'] == f['gamen'] and c2['code'] == 'A-100' and c2['nashi'] == '120' != k['gamen']),
        ('FALSE は 0、TRUE は 1 と書いても同じ結果', k['kihon_0'] == k['kihon'] and k['ten_89_1'] == k['ten_89']),
        ('省略した式で出た 120 は A-100 の単価', k['bara_d'] == tanka('bara', 'A-100')),
        ('FALSE を指定すると D-400 の正しい単価 480', k['bara_d_false'] == tanka('bara', 'D-400') == '480'),
        ('商品名から商品コードは INDEX と MATCH で取れる（みかんは2番目・B-200）', k['index_match'] == 'B-200' and k['match_dake'] == '2'),
        ('列を足す前は 150、足した後は産地、列番号を 4 に直すと 150',
         (k['sonyu_mae'], k['sonyu_ato'], k['sonyu_naoshi']) == ('150', 'フィリピン', '150')),
        ('列を足すと式の範囲は A2:D6 に広がり、列番号は 3 のまま', 'A2:D6,3,' in f['sonyu_ato']),
        ('同じコードが2行ある時は上の行（120・りんご）', k['kasanari'] == '120' and k['kasanari_mei'] == 'りんご'),
        ('小文字で探しても見つかる', k['komoji'] == k['kihon'] and '"c-300"' in f['komoji']),
        ('別のシートの表を探して 150', k['betsu'] == '150' and '商品!' in f['betsu']),
        ('関数名の打ち間違いは #NAME?', k['name_kansuu'] == '#NAME?'),
        ('空白つきの「りんご」は4文字で、TRIM すると3文字', (k['kuhaku_len'], k['kuhaku_trim']) == ('4', '3')),
        ('IFNA で「該当なし」、"" なら何も出ない', k['ifna'] == '該当なし' and k['ifna_kara'] == ''),
        ('IFERROR は #REF! も隠し、IFNA は隠さない', k['iferror_ref'] == '該当なし' and k['ifna_ref'] == '#REF!'),
        ('~ を付けると * と ? そのものを探せる（付けない * は最初の行）',
         (k['tilde_nashi'], k['tilde_hoshi'], k['tilde_hatena']) == ('プラス', 'アスタリスク', 'クエスチョン')),
        # 2026-12-29 の見直しで本文へ足した言い切りの分
        ('最初の画面の E1 と F1 は見出し（商品コード・単価）', hyo['gamen'][0][4] == '商品コード' and hyo['gamen'][0][5] == '単価'),
        ('4つ目の引数を省略した式は、TRUE を指定した式と同じ結果', k['bara_d'] == k['bara_d_true']),
        ('同じ値の2行の例は完全一致（FALSE）の式で、表の A-100 は2行目と4行目',
         f['kasanari'].endswith(',FALSE)') and [i + 1 for i, r in enumerate(hyo['kasanari']) if r[0] == 'A-100'] == [2, 4]),
        ('別のシートの例は「注文」の表の B2 が C-300', hyo['betsu'][1][1] == 'C-300' and 'B2,' in f['betsu']),
        ('名前に空白のあるシートは \' \' で囲むと探せる（150）',
         k['betsu_kuhaku'] == '150' and "'商品 一覧'!" in f['betsu_kuhaku']),
        ('エラーの例の範囲は3列（A2:C6）で、列番号 4 が #REF!、0 が #VALUE!',
         'A2:C6,4,' in f['ref'] and 'A2:C6,0,' in f['value']),
        ('エラーの例の表は A1:C6（見出し＋5行・3列）', len(hyo['rei']) == 6 and all(len(r) == 3 for r in hyo['rei'])),
        ('検索値の後ろに &"" を付けると、文字列の 200 と同じ結果（鈴木）',
         '200&""' in f['moji_naoshi'] and k['moji_naoshi'] == k['moji_moji'] == '鈴木'),
        ('A2 の空白を消すと、同じ式で単価 120 が出る',
         f['kuhaku_naoshi'] == f['kuhaku_ng'] and k['kuhaku_naoshi'] == '120'
         and hyo['kuhaku'][1][0] == 'りんご ' and hyo['kuhaku_ato'][1][0] == 'りんご'),
    ]
    ng = [n for n, ok in joken if not ok]
    if ng:
        raise SystemExit('本文の言い切りと記録が合わない: ' + ' ／ '.join(ng))
    return len(joken)


def shiki_html(s):
    """式を、カンマの後ろでだけ折り返せるように区切る。文字は足さない（写した時は記録の式のまま）。"""
    parts = re.findall(r'[^,]*,|[^,]+$', s)
    out = '<wbr>'.join('<span class="ku">%s</span>' % html.escape(p) for p in parts)
    if html.unescape(re.sub(r'<[^>]+>', '', out)) != s:
        raise SystemExit('式の区切りで文字が変わった: ' + s)
    return out


def kekka_span(t):
    cls = 'kekka err' if t.startswith('#') else 'kekka'
    return '<span class="%s">%s</span>' % (cls, html.escape(t))


def sheet_table(rows, moji_retsu=(), ate=(), retsu=None, gyo=None):
    """シートの形の表。1行目は見出し。列は A から。moji_retsu＝文字として入れた列（1始まり。左に寄せる）。
    ate＝色を付けて見せるセル（'E2' の形）。retsu＝見せる列（'A-C' の形）、gyo＝見せる行（'1-2' の形）。無ければ全部。"""
    n = max(len(r) for r in rows)
    c0, c1 = 0, n - 1
    if retsu:
        a, _, b = retsu.partition('-')
        c0, c1 = ord(a) - ord('A'), ord(b or a) - ord('A')
    r0, r1 = 1, len(rows)
    if gyo:
        a, _, b = gyo.partition('-')
        r0, r1 = int(a), int(b or a)
    if not (0 <= c0 <= c1 < n and 1 <= r0 <= r1 <= len(rows)):
        raise SystemExit('表の範囲が記録の外: %s %s' % (retsu, gyo))
    out = ['<div class="scroll">', '<table class="sheet">', '<thead><tr><th></th>']
    out += ['<th>%s</th>' % chr(ord('A') + j) for j in range(c0, c1 + 1)]
    out.append('</tr></thead>')
    out.append('<tbody>')
    for i in range(r0 - 1, r1):
        row = rows[i]
        out.append('<tr><th>%d</th>' % (i + 1))
        for j in range(c0, c1 + 1):
            v = row[j] if j < len(row) else ''
            # 後ろの空白は見えないので、そのまま出さない（表の中身の説明は本文で）
            suuchi = re.fullmatch(r'-?\d+', v) and i > 0 and (j + 1) not in moji_retsu
            names = (['su'] if suuchi else []) + (['ate'] if '%s%d' % (chr(ord('A') + j), i + 1) in ate else [])
            cls = ' class="%s"' % ' '.join(names) if names else ''
            out.append('<td%s>%s</td>' % (cls, html.escape(v.strip())))
        out.append('</tr>')
    out += ['</tbody>', '</table>', '</div>']
    return '\n'.join(out)


def copy_table(rows):
    out = ['<div class="scroll">', '<table class="hyo">',
           '<thead><tr><th>行</th><th>E列</th><th>F列（$なし）</th><th>G列（$あり）</th></tr></thead>', '<tbody>']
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
                return shiki_html(s['shiki'])
            if kind == 'r':
                return kekka_span(s['kekka'])
            return html.escape(s['kekka'])
        if kind == 'hyo':
            # {{hyo:表の id}} か {{hyo:表の id:列の範囲}} か {{hyo:表の id:列の範囲:行の範囲}}
            hid, _, han = rest.partition(':')
            retsu, _, gyo = han.partition(':')
            if hid not in rec['hyo']:
                raise SystemExit('記録に無い表: ' + hid)
            return sheet_table(rec['hyo'][hid], rec.get('moji_retsu', {}).get(hid, ()),
                               rec.get('ate', {}).get(hid, ()), retsu or None, gyo or None)
        if key == 'copy':
            return copy_table(rec['copy'])
        if kind == 'c':
            gyo, _, name = rest.partition(':')
            row = [c for c in rec['copy'] if str(c['gyo']) == gyo]
            return shiki_html(row[0][name]) if name.endswith('_shiki') else html.escape(row[0][name])
        if key == 'hi':
            return hi_ja(rec['hi'])
        if key == 'yonda_hi':
            return hi_ja(rec['yonda_hi'])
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
        # 文の決まり（README）。題と説明の文も同じ決まりで見る
        ng = hyoki_check.shiraberu(page) + hyoki_check.shiraberu('<body><p>%s</p><p>%s</p></body>' % (title, desc))
        if ng:
            raise SystemExit('文の決まりに合わない所がある（%s）: ' % dst + ' ／ '.join('%s「%s」' % x for x in ng[:12]))
        outp = os.path.join(ROOT, dst)
        os.makedirs(os.path.dirname(outp), exist_ok=True)
        io.open(outp, 'w', encoding='utf-8', newline='\n').write(page)
        n_all = len(rec['shiki']) if rec else 0
        print(dst, len(page), '字', '式の記録 %d のうち本文で使った %d・言い切りの条件 %d 個とも合う' % (n_all, len(used), n_joken) if rec else '')
        print('  文の決まり 合わない所 0', hyoki_check.kazoeru(page))
        if rec:
            nokori = sorted(set(rec['shiki']) - used)
            if nokori:
                print('  本文で使っていない記録:', ', '.join(nokori))


if __name__ == '__main__':
    sys.exit(main())
