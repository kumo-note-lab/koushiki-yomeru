# -*- coding: utf-8 -*-
"""公開されているデータを取り、今の値を data/genzai.json に残す（情シス版の毎日の見張り）。

取る先は2つだけ。どちらも登録も鍵も要らない。
  1. endoflife.date の API（MIT ライセンス）…… 終了日の見張り
  2. Microsoft 365 ロードマップの API ………… 予定の月・状態・題

公式ページの日付（data/kigen.json の hi）は書き換えない。違いが出た行は chigau に並べ、画面では「確認中」になる。
台帳にない新しい版は atarashii に、もとの説明が変わった予定は naosu に並べる（日本語の文は、書き直すまで出さない）。
取れなかった時は前の genzai.json を残し、終了コード 1 で終わる。

  python -X utf8 tools/toru.py            # 取って data/genzai.json を書く
  python -X utf8 tools/toru.py --miru     # 取って比べるだけ（書かない）
"""
import concurrent.futures
import datetime
import hashlib
import html
import io
import json
import os
import re
import sys
import time
import urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')
EOL = 'https://endoflife.date/api/v1/products/%s'
M365 = 'https://www.microsoft.com/releasecommunications/api/v2/m365'
UA = 'Mozilla/5.0 (compatible; feed-check/1.0)'
JST = datetime.timezone(datetime.timedelta(hours=9))
# 予定として数える状態と、対象のクラウド（一般の企業向け）
IKITERU = ('In development', 'Rolling out')
SEKAI = 'Worldwide (Standard Multi-Tenant)'


def yomu(name):
    p = os.path.join(DATA, name)
    return json.load(io.open(p, encoding='utf-8')) if os.path.exists(p) else None


def get(url):
    for i in (1, 2, 3):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': UA, 'Accept': 'application/json'})
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.loads(r.read().decode('utf-8-sig'))
        except Exception as e:  # 通信・JSON の崩れ。3回だめなら止める
            err = e
            if i < 3:
                time.sleep(2 * i)
    raise RuntimeError('%s … %s' % (url, err))


def eol_atai(o, han, ran):
    """endoflife.date の1製品から、その版の欄の日付を取る。版が消えていれば None。"""
    for r in o['result']['releases']:
        if r['name'] == han:
            return r.get(ran)
    return None


def genbun(x):
    """ロードマップの1件から、日本語の文のもとになる所だけを取り出す。"""
    t = re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', x.get('description') or ''))).strip()
    return {'id': x['id'], 'title': x['title'].strip(), 'description': t, 'products': x.get('products') or [], 'platforms': x.get('platforms') or []}


def shirushi(x):
    """もとの説明の印。題・説明・製品・対象の端末のどれかが変われば、別の印になる。"""
    g = genbun(x)
    s = json.dumps([g['title'], g['description'], sorted(g['products']), sorted(g['platforms'])], ensure_ascii=False)
    return hashlib.sha256(s.encode('utf-8')).hexdigest()[:12]


def henka(mae, ato):
    """前の回と今の値を比べて、予定の月か状態が変わった物を並べる（ページの「最近変わった予定」とSNSの下書きに使う）。"""
    out = []
    for i, a in ato['m365'].items():
        b = (mae or {}).get('m365', {}).get(i)
        if not b:
            continue
        for k in ('joutai', 'tsuki'):
            if a[k] != b[k] and a[k] and b[k]:
                out.append({'hi': ato['toru'][:10], 'id': int(i), 'nani': k, 'mae': b[k], 'ato': a[k]})
    return out


def matomeru(kigen, m365, eol, road, ima):
    """台帳2つと取ったデータから、今の値を1つにまとめる。"""
    if len(road) < 500:
        raise RuntimeError('ロードマップの件数が少なすぎる: %d' % len(road))
    g, chigau = {}, []
    for r in kigen['gyou']:
        p, han, ran = r['eol']
        v = eol_atai(eol[p], han, ran)
        g[r['id']] = v
        if v != r['hi']:
            chigau.append({'id': r['id'], 'na': r['na'], 'daichou': r['hi'], 'ima': v})
    atarashii = [{'seihin': p, 'na': x['name']} for p, o in sorted(eol.items()) for x in o['result']['releases']
                 if x['name'] not in kigen['shitteiru'].get(p, []) and not re.search(kigen['tobasu'].get(p, '$^'), x['name'])]
    by = {x['id']: x for x in road}
    m, nai, naosu, matsu = {}, [], [], []
    furui = (ima - datetime.timedelta(days=30)).strftime('%Y-%m-%d')
    for r in m365['gyou']:
        x = by.get(r['id'])
        if x is None:
            nai.append(r['id'])
            continue
        m[str(r['id'])] = {'dai': x['title'].strip(), 'tsuki': x.get('generalAvailabilityDate') or '',
                           'joutai': x['status'], 'koushin': x['modified'][:10]}
        if r.get('moto') != shirushi(x):  # もとの説明が変わった
            naosu.append(r['id'])
            if x['status'] in IKITERU or x['modified'][:10] >= furui:
                matsu.append({'id': r['id'], 'tsuki': x.get('generalAvailabilityDate') or '', 'seihin': r['seihin'], 'dai': x['title'].strip(), 'naosu': True})
    # 製品と月ごとの件数（予定の数）。日本語の1文がまだ無い物の一覧も作る
    kazu = {}
    kaita = {r['id'] for r in m365['gyou']} | {r['id'] for r in m365.get('nozoku', [])}
    tsugi = [(ima.year * 12 + ima.month - 1 + i) for i in range(4)]
    tsuki = ['%04d-%02d' % (t // 12, t % 12 + 1) for t in tsugi]
    for s in m365['seihin']:
        kazu[s['id']] = {t: 0 for t in tsuki}
    for x in road:
        if x['status'] not in IKITERU or SEKAI not in (x.get('cloudInstances') or []):
            continue
        t = x.get('generalAvailabilityDate')
        ataru = [s['id'] for s in m365['seihin'] if set(s['api']) & set(x.get('products') or [])]
        for s in ataru:
            if t in kazu[s]:
                kazu[s][t] += 1
        if ataru and t in tsuki and x['id'] not in kaita:
            matsu.append({'id': x['id'], 'tsuki': t, 'seihin': ataru[0], 'dai': x['title'].strip()})
    return {'toru': ima.strftime('%Y-%m-%d %H:%M'), 'kigen': g, 'chigau': chigau, 'atarashii': atarashii, 'm365': m, 'nai': nai, 'naosu': naosu,
            'kazu': kazu, 'matsu': sorted(matsu, key=lambda x: (not x.get('naosu'), x['tsuki'], x['id'])), 'road': len(road)}


def main(argv):
    kigen, m365 = yomu('kigen.json'), yomu('m365.json')
    seihin = sorted({r['eol'][0] for r in kigen['gyou']})
    with concurrent.futures.ThreadPoolExecutor(5) as ex:
        fr = ex.submit(get, M365)
        fe = {p: ex.submit(get, EOL % p) for p in seihin}
        road = fr.result()['value']
        eol = {p: f.result() for p, f in fe.items()}
    ima = datetime.datetime.now(JST)
    o = matomeru(kigen, m365, eol, road, ima)
    kawatta = henka(yomu('genzai.json'), o)
    if '--miru' not in argv:
        # 変わった記録は60日ぶんだけ残す
        nokosu = (ima - datetime.timedelta(days=60)).strftime('%Y-%m-%d')
        R = [r for r in (yomu('rireki.json') or []) if r['hi'] >= nokosu] + kawatta
        io.open(os.path.join(DATA, 'rireki.json'), 'w', encoding='utf-8', newline='\n').write(
            '[' + ','.join('\n ' + json.dumps(r, ensure_ascii=False) for r in R) + '\n]\n')
        io.open(os.path.join(DATA, 'genzai.json'), 'w', encoding='utf-8', newline='\n').write(
            json.dumps(o, ensure_ascii=False, indent=1) + '\n')
    print('取った', o['toru'], '終了日 %d 行（違う %d）' % (len(o['kigen']), len(o['chigau'])),
          '予定 %d 件（見つからない %d）' % (len(o['m365']), len(o['nai'])), 'ロードマップ全体 %d 件' % o['road'],
          '日本語を書く予定 %d 件（うち説明が変わった %d）' % (len(o['matsu']), len(o['naosu'])), '前の回から変わった予定 %d 件' % len(kawatta), '新しい版 %d' % len(o['atarashii']))
    for c in o['chigau']:
        print('  ★公式で確認し直す:', c['na'], '台帳', c['daichou'], '→ 今', c['ima'])
    for c in o['atarashii']:
        print('  ★台帳にない新しい版:', c['seihin'], c['na'], '→ 公式で確認して kigen.json の gyou か shitteiru に足す')
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main(sys.argv[1:]))
    except Exception as e:
        print('★取れなかった（前の genzai.json のまま）:', e)
        sys.exit(1)
