# -*- coding: utf-8 -*-
"""data/*.json から、情報システム担当者向けの2ページを作る。

  kigen/index.html  サポート終了日の一覧（data/kigen.json の日付だけを出す）
  m365/index.html   Microsoft 365の変更予定（data/m365.json の日本語と、data/genzai.json の予定の月・状態）

公開データの今の値（data/genzai.json）と台帳の日付が違う行は、日付を出さずに「確認中」にする。
作ったページの文は tools/hyoki_check.py で README の「文の決まり」と照らし、合わない所があれば書き出さずに止まる。

  python -X utf8 build_joushisu.py
"""
import datetime
import html
import io
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(ROOT, 'tools'))
import hyoki_check  # noqa: E402

E = html.escape
ROADMAP = 'https://www.microsoft.com/microsoft-365/roadmap'
RELEASE = 'https://learn.microsoft.com/ja-jp/windows/deployment/update/release-cycle'
SEIHIN = 'https://learn.microsoft.com/ja-jp/lifecycle/products/'
NAOSU = '公式の説明が変わったため、日本語の文を確認し直しています。'
JOUTAI = {'In development': ('開発中', ''), 'Rolling out': ('順次提供中', ' junji'),
          'Launched': ('提供済み', ' sumi'), 'Cancelled': ('取りやめ', ' yame')}
YOUBI = '月火水木金土日'
# 見出しの下に置く、その日付の意味（公式ページの説明を自分の言葉にした物）
IMI = {
    'Amazon RDS・Amazon Aurora': '標準サポートの終了日です。過ぎても使えますが、延長サポートの追加料金がかかります。',
    'Amazon ElastiCache': '標準サポートの終了日です。過ぎても使えますが、延長サポートの追加料金がかかります。',
    'Amazon EKS': '標準サポートの終了日と、延長サポートの終了日です。延長サポートの期間は、クラスターの時間あたりの追加料金がかかります。',
    'AWS Lambda': 'ランタイムが廃止される日です。関数の作成と更新は、廃止のあとも一定の期間はできます。',
}


def yomu(name, nai=None):
    p = os.path.join(ROOT, 'data', name)
    return json.load(io.open(p, encoding='utf-8')) if os.path.exists(p) else nai


def d(iso):
    return datetime.date(*map(int, iso.split('-')))


def hizuke(iso, youbi=True):
    x = d(iso)
    return '%d年%d月%d日' % (x.year, x.month, x.day) + ('（%s）' % YOUBI[x.weekday()] if youbi else '')


def tsuki(ym):
    return '%d年%d月' % (int(ym[:4]), int(ym[5:7]))


# ---------------------------------------------------------------- サポート終了日
def getsurei(kyou, n=3):
    """月例の更新の日時（日本時間）。毎月第2火曜日・米国太平洋時間の午前10時。"""
    out, y, m = [], kyou.year, kyou.month
    while len(out) < n:
        ka = [x for x in range(1, 15) if datetime.date(y, m, x).weekday() == 1][1]
        # 米国の夏時間：3月の第2日曜から11月の第1日曜まで
        haru = [x for x in range(1, 15) if datetime.date(y, 3, x).weekday() == 6][1]
        aki = [x for x in range(1, 8) if datetime.date(y, 11, x).weekday() == 6][0]
        natsu = datetime.date(y, 3, haru) <= datetime.date(y, m, ka) < datetime.date(y, 11, aki)
        t = datetime.datetime(y, m, ka, 10) + datetime.timedelta(hours=16 if natsu else 17)
        if t.date() >= kyou:
            out.append(t)
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def namae(r):
    """小見出しの下では、見出しと重なる言葉を外す。"""
    n = r['na']
    if r['ko'] in ('AWS Lambda', 'Windows 11', 'Windows 10'):
        return n.replace(r['ko'] + ' ', '')
    m = re.fullmatch(r'Amazon EKS（(.+)）', n) if r['ko'] == 'Amazon EKS' else None
    return m.group(1) if m else n


def kigen_li(r, kakuninchu, mijikai=False, shurui=True, owatta=False):
    na = namae(r) if mijikai else r['na']
    if r['id'] in kakuninchu:
        ato, hi = '', '日付を確認中'
    else:
        ato = '<b class="ato sumi">終了</b>' if owatta else '<b class="ato" data-hi="%s"></b>' % r['hi']
        hi = '<time datetime="%s">%s</time>' % (r['hi'], hizuke(r['hi']))
        if shurui:
            hi += '<span class="shurui">%s</span>' % E(r['shurui'])
    chu = E(r['chu']) + ('<a href="%s">ESUの説明（公式）</a>' % E(r['chu_url']) if r.get('chu_url') else '')
    chu = '<span class="chusha">%s</span>' % chu if chu else ''
    return '<li%s><a href="%s">%s</a>%s<span class="hi">%s</span>%s</li>' % (
        '' if not mijikai else ' id="%s"' % r['id'], E(r['koushiki']), E(na), ato, hi, chu)


def kakunin(G):
    """公式ページで確認した日。行によって違うときは、はじめとおわりを出す。"""
    a, b = min(r['kakunin'] for r in G), max(r['kakunin'] for r in G)
    return hizuke(a, False) + ('に' if a == b else 'から%sに' % hizuke(b, False))


def kigen_page(K, gen, kyou):
    chuu = {c['id'] for c in gen['chigau']}
    G = sorted(K['gyou'], key=lambda r: (r['hi'], r['na']))
    mada = [r for r in G if d(r['hi']) >= kyou or r['id'] in chuu]
    # 終わったが、有償の延長が続いている版は、畳まずに残す
    encho = [r for r in G if r not in mada and r.get('enchou') and d(r['enchou']) >= kyou]
    owari = [r for r in G if r not in mada and r not in encho]
    tsugi = [r for r in mada if r['id'] not in chuu and (d(r['hi']) - kyou).days <= 90]
    if len(tsugi) < 5:
        tsugi = [r for r in mada if r['id'] not in chuu][:5]
    o = ['<p class="kicker"><a href="../">公式が読める</a></p>', '<h1>サポート終了日の一覧</h1>',
         '<p class="lead">Excel、Windows、サーバー製品と、AWSで使うデータベースや実行環境の、サポートが終わる日の一覧です。</p>',
         '<p>日付は、%s公式ページで確認したものです。製品名を押すと、その公式ページが開きます。</p>' % kakunin(K['gyou']),
         '<p>サポートが終わったMicrosoftの製品には、新しいセキュリティ更新プログラムと技術サポートが提供されません。有償の延長などの対象になっているものは除きます。</p>',
         '<p>載せているのは、主な版です。ここにないMicrosoftの製品は、<a href="%s">公式の製品の一覧</a>で調べられます。</p>' % SEIHIN,
         '<p class="kakunin">変更がないかを最後に調べた日：%s</p>' % hizuke(gen['toru'][:10], False)]
    if chuu:
        o.append('<p class="oshirase">%d件の日付を確認中です。決まるまで、日付を出していません。</p>' % len(chuu))
    if gen.get('atarashii'):
        o.append('<p class="oshirase">新しい版が%d件見つかりました。公式ページで確認してから載せます。</p>' % len(gen['atarashii']))
    o += ['<nav class="mokuji"><p>目次</p><ul>', '<li><a href="#tsugi">次に終わるもの</a></li>']
    o += ['<li><a href="#%s">%s</a></li>' % (g['id'], E(g['na'])) for g in K['gun']]
    o += ['<li><a href="#getsurei">月例の更新の日時</a></li>', '</ul></nav>']
    o += ['<h2 id="tsugi">次に終わるもの</h2>', '<ul class="kigen">'] + [kigen_li(r, chuu) for r in tsugi] + ['</ul>']
    for g in K['gun']:
        o.append('<h2 id="%s">%s</h2>' % (g['id'], E(g['na'])))
        ko = []
        for r in K['gyou']:
            if r['gun'] == g['id'] and r['ko'] not in ko:
                ko.append(r['ko'])
        for k in ko:
            L = [r for r in encho + mada if r['gun'] == g['id'] and r['ko'] == k]
            if not L:
                continue
            if k:
                o.append('<h3>%s</h3>' % E(k))
            if k in IMI:
                o.append('<p>%s</p>' % IMI[k])
            o += ['<ul class="kigen">'] + [kigen_li(r, chuu, True, k == 'Amazon EKS', r in encho) for r in L] + ['</ul>']
        L = [r for r in owari if r['gun'] == g['id']]
        if L:
            o += ['<details><summary>もう終わったもの（%d件）</summary>' % len(L), '<ul class="kigen">']
            o += [kigen_li(r, chuu, True, r['shurui'] != 'サポート終了').replace('>%s</a>' % E(namae(r)), '>%s</a>' % E(r['na'])) for r in reversed(L)]
            o += ['</ul></details>']
    o += ['<h2 id="getsurei">月例の更新の日時</h2>',
          '<p>Microsoftの月例のセキュリティ更新プログラムは、米国太平洋時間の毎月第2火曜日の午前10時に公開されます。日本では、次の日時になります。</p>', '<ul>']
    o += ['<li>%s 午前%d時</li>' % (hizuke(t.date().isoformat()), t.hour) for t in getsurei(kyou)]
    o += ['</ul>', '<p><a class="soto" href="%s">公式の説明（更新プログラムのリリースの周期）</a></p>' % RELEASE,
          '<details><summary>この一覧について</summary>', '<ul>',
          '<li>日付は、公式ページの表記に合わせています。Microsoftの製品の日付は、米国太平洋時間のものです。</li>',
          '<li>毎日、公開データの<a href="https://endoflife.date/">endoflife.date</a>と照らして、変更がないかを調べています。公式ページを毎日開いているわけではありません。</li>',
          '<li>違いが見つかった行は、公式ページで確認し直すまで日付を出しません。</li>',
          '<li>「終了」と出ている行は、サポートが終わったあとも、有償の延長を利用できる期間が残っているものです。</li>',
          '<li>契約や有償の延長で、使える期間が変わることがあります。大事な判断の前に、公式ページを確認してください。</li>',
          '</ul></details>']
    return dict(title='サポート終了日の一覧（Excel・Windows・サーバー製品・AWS）', body='\n'.join(o),
                description='Excel、Windows、Windows Server、SQL Server、AWSのサポート終了日を、公式ページで確認した日付でまとめた一覧です。')


# ---------------------------------------------------------------- Microsoft 365
def yotei_li(r, x, na, tsuki_mo=False):
    nm, cls = JOUTAI[x['joutai']]
    t = '<span>%sの予定</span>' % tsuki(x['tsuki']) if tsuki_mo and x['tsuki'] else ''
    return '<li id="m%d"><p class="atama">%s<span class="joutai%s">%s</span>%s</p><p>%s%s</p></li>' % (
        r['id'], '<b>%s</b>' % E(na) if na else '', cls, nm, t, E(r['ja']), koushiki(r['id']))


def koushiki(i):
    return '<a class="moto" href="%s?id=%d">公式の説明（%d）</a>' % (ROADMAP, i, i)


def tsukigoto(L, ima, na=None):
    """今月から先を月ごとに、そのあとに予定の月を過ぎた物。na＝製品の名前を引く関数（管理者の節だけ）。"""
    o, saki = [], []
    y, m = int(ima[:4]), int(ima[5:7])
    raigetsu = '%04d-%02d' % ((y, m + 1) if m < 12 else (y + 1, 1))
    for t in sorted({x['tsuki'] for r, x in L if x['tsuki'] >= ima}):
        M = [z for z in L if z[1]['tsuki'] == t]
        G = ['<ul class="yotei">'] + [yotei_li(r, x, na(r) if na else '') for r, x in M] + ['</ul>']
        if t <= raigetsu:
            o += ['<h3>%sの予定（%d件）</h3>' % (tsuki(t), len(M))] + G
        else:  # 再来月から先は畳む
            saki += ['<details class="chu"><summary>%sの予定（%d件）</summary>' % (tsuki(t), len(M))] + G + ['</details>']
    M = [z for z in L if z[1]['tsuki'] < ima]
    if M:
        o += ['<h3>予定の月を過ぎたもの（%d件）</h3>' % len(M), '<ul class="yotei">']
        o += [yotei_li(r, x, na(r) if na else '', True) for r, x in M] + ['</ul>']
    return o + saki


def m365_page(M, gen, rireki, kyou):
    ima = kyou.strftime('%Y-%m')
    # もとの説明が変わった物は、日本語を書き直すまで、前の文を出さない
    M = dict(M, gyou=[dict(r, ja=NAOSU) if r['id'] in gen.get('naosu', []) else r for r in M['gyou']])
    seihin = {s['id']: s['na'] for s in M['seihin']}
    by = {r['id']: r for r in M['gyou']}
    A = [(r, gen['m365'][str(r['id'])]) for r in M['gyou'] if str(r['id']) in gen['m365']]
    ikiteru = [(r, x) for r, x in A if x['joutai'] in ('In development', 'Rolling out')]
    # 提供済み・取りやめは、変わってから30日だけ残す
    owari = [(r, x) for r, x in A if x['joutai'] in ('Launched', 'Cancelled') and (kyou - d(x['koushin'])).days <= 30]
    # 並び：今月から先を月の順に、そのあとに予定の月を過ぎた物（新しい順）
    jun = lambda z: (z[1]['tsuki'] < ima, z[1]['tsuki'] if z[1]['tsuki'] >= ima else ''.join(chr(255 - ord(c)) for c in z[1]['tsuki']), z[1]['joutai'] != 'Rolling out')
    ikiteru.sort(key=jun)
    kanri = [z for z in ikiteru if z[0].get('kanri')]
    o = ['<p class="kicker"><a href="../">公式が読める</a></p>', '<h1>Microsoft 365の変更予定</h1>',
         '<p class="lead">Excel、Teams、Outlookなどに予定されている変更を、1件ずつ短い日本語にまとめています。</p>',
         '<p>もとの情報は、Microsoftが英語で公開しているロードマップです。予定は、変わったり、取りやめになったりすることがあります。</p>',
         '<p class="kakunin">最後に確認した日：%s</p>' % hizuke(gen['toru'][:10], False)]
    KA = [z for z in rireki if (kyou - d(z['hi'])).days <= 14 and z['id'] in by]
    toc = []
    if KA:
        toc.append(('kawatta', '最近変わった予定', len(KA)))
    toc.append(('kanri', '管理者の設定に関わる変更', len(kanri)))
    P = {s: [z for z in ikiteru if z[0]['seihin'] == s and not z[0].get('kanri')] for s in seihin}
    toc += [(s, seihin[s], len(P[s])) for s in seihin if P[s]]
    if owari:
        toc.append(('owari', '提供が始まったもの、取りやめになったもの', len(owari)))
    o += ['<nav class="mokuji"><p>目次</p><ul>'] + ['<li><a href="#%s">%s（%d件）</a></li>' % (a, E(b), c) for a, b, c in toc] + ['</ul></nav>']
    if KA:
        o += ['<h2 id="kawatta">最近変わった予定</h2>', '<ul class="yotei">']
        for z in sorted(KA, key=lambda z: z['hi'], reverse=True):
            r = by[z['id']]
            if z['nani'] == 'joutai':
                t = '%sから%sに変わりました。' % (JOUTAI[z['mae']][0], JOUTAI[z['ato']][0])
            else:
                t = '予定の月が、%sから%sに変わりました。' % (tsuki(z['mae']), tsuki(z['ato']))
            o.append('<li><p class="atama"><b>%s</b><span>%d月%d日に変更</span></p><p>%s</p><p>%s%s</p></li>' % (
                E(seihin[r['seihin']]), d(z['hi']).month, d(z['hi']).day, t, E(r['ja']), koushiki(r['id'])))
        o.append('</ul>')
    o += ['<h2 id="kanri">管理者の設定に関わる変更</h2>', '<p>ポリシーや管理センターの設定が増える、または変わるものです。</p>']
    o += tsukigoto(kanri, ima, lambda r: seihin[r['seihin']])
    rai = '%04d-%02d' % ((kyou.year, kyou.month + 1) if kyou.month < 12 else (kyou.year + 1, 1))
    for s in seihin:
        if not P[s]:
            continue
        o.append('<h2 id="%s">%s</h2>' % (s, E(seihin[s])))
        if any(z['seihin'] == s for z, x in kanri):
            o.append('<p><a href="#kanri">管理者の設定に関わるもの</a>は、上にまとめています。</p>')
        if gen['kazu'][s].get(rai) == 0:
            o.append('<p>%sに予定されている%sの変更は、公式のロードマップにはありませんでした。</p>' % (tsuki(rai), E(seihin[s])))
        o += tsukigoto(P[s], ima)
        N = [m['tsuki'] for m in gen['matsu'] if m['seihin'] == s and not m.get('naosu')]
        if N:
            o.append('<p>日本語の文がまだない予定：%s</p>' % '、'.join('%sが%d件' % (tsuki(t), N.count(t)) for t in sorted(set(N))))
    if owari:
        o += ['<h2 id="owari">提供が始まったもの、取りやめになったもの</h2>', '<ul class="yotei">']
        o += [yotei_li(r, x, seihin[r['seihin']]) for r, x in sorted(owari, key=lambda z: z[1]['koushin'], reverse=True)] + ['</ul>']
    o += ['<p><a class="soto" href="%s">公式のロードマップ（英語）</a></p>' % ROADMAP,
          '<details><summary>この一覧について</summary>', '<ul>',
          '<li>予定の月と状態は、毎日、公式のロードマップのデータから取り直しています。</li>',
          '<li>日本語の文は、公式の英語の説明をもとにAIで書き、もとの説明と照らしたものです。公式の翻訳ではありません。</li>',
          '<li>公式の説明が変わったときは、日本語の文をいったん外して、書き直します。</li>',
          '<li>載せているのは、一般の企業向けのMicrosoft 365の予定です。政府機関向けの予定は含みません。</li>',
          '<li>「予定」は、一般提供が始まる予定の月です。組織ごとに届く時期は違います。</li>',
          '</ul></details>']
    return dict(title='Microsoft 365の変更予定（Excel・Teams・Outlook・SharePoint・OneDrive）', body='\n'.join(o),
                description='Microsoft 365のロードマップに載っている変更の予定を、1件ずつ短い日本語にまとめた一覧です。管理者の設定に関わる変更を先に載せています。')


def tsukuru(page):
    s = io.open(os.path.join(ROOT, 'src', '_layout_joushisu.html'), encoding='utf-8').read()
    for k in ('title', 'description', 'body'):
        v = page[k] if k == 'body' else E(page[k])
        s = s.replace('{{%s}}' % k, v + ('｜公式が読める' if k == 'title' else ''))
    return s.replace('{{root}}', '../')


def kensa(name, s):
    """書き出す前の検査。1件でもあれば書き出さない。"""
    ng = ['%s … %s' % x for x in hyoki_check.shiraberu(s)]
    for w in ('{{', '}}', 'None', 'nan', '%s', '%d', 'undefined'):
        if w in s:
            ng.append('埋まっていない所 … ' + s[max(0, s.index(w) - 30):s.index(w) + 20])
    ids = re.findall(r'\sid="([^"]+)"', s)
    ng += ['同じ id が2つ … ' + i for i in sorted(set(ids)) if ids.count(i) > 1]
    ng += ['行き先の無いリンク … #' + a for a in re.findall(r'href="#([^"]+)"', s) if a not in ids]
    for u in re.findall(r'href="(https?://[^"]+)"', s):
        if not re.match(r'https://(learn\.microsoft\.com|www\.microsoft\.com|docs\.aws\.amazon\.com|aws\.amazon\.com|endoflife\.date)/', u):
            ng.append('決めていない行き先 … ' + u)
    if ng:
        print('★%s：%d件。書き出さない' % (name, len(ng)))
        for x in ng[:20]:
            print('   ', x)
    return ng


def main(kyou=None):
    K, M, gen, rireki = yomu('kigen.json'), yomu('m365.json'), yomu('genzai.json'), yomu('rireki.json', [])
    kyou = kyou or d(gen['toru'][:10])
    out = {'kigen': tsukuru(kigen_page(K, gen, kyou)), 'm365': tsukuru(m365_page(M, gen, rireki, kyou))}
    if sum(len(kensa(n, s)) for n, s in out.items()):
        return 1
    for n, s in out.items():
        os.makedirs(os.path.join(ROOT, n), exist_ok=True)
        io.open(os.path.join(ROOT, n, 'index.html'), 'w', encoding='utf-8', newline='\n').write(s)
        print('作った %s/index.html %d バイト' % (n, len(s.encode('utf-8'))))
    return 0


if __name__ == '__main__':
    sys.exit(main())
