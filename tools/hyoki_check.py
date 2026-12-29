# -*- coding: utf-8 -*-
"""作ったページの文を、README の「文の決まり」と照らす。build.py が呼び、1件でもあれば止まる。

見る物（式・表の中身は見ない。<pre> と <code> の中は外してから数える）
  1. 形式名詞の漢字（〜する事・〜の時・〜した物・〜の所）
  2. 英数字と、かな・漢字の間の半角の空白
  3. 使わない言い回し（SAKERU）
数えるだけの物（止めない）
  「公式ヘルプ」の回数・文の数・20字以下の文・同じ文末が3回続く所

  python -X utf8 tools/hyoki_check.py            # index.html と vlookup/index.html
  python -X utf8 tools/hyoki_check.py a.html     # 指定したファイル
"""
import html
import io
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

KANA_KANJI = 'ぁ-んァ-ヶ一-龥々ー'
# ひらがなの後ろの 事・時・物・所 で、後ろに漢字・カタカナが続かない物（時間・物価・所在 は当たらない）
KEISHIKI = re.compile('(?<=[ぁ-ん])[事時物所](?![一-龥々ァ-ヶー])')
# 英数字や記号と、かな・漢字の間の半角の空白
WAOU = re.compile('[%s、。」）] (?=[A-Za-z0-9#$=*?~"\'])|(?<=[A-Za-z0-9!?)\\]"*~%%]) (?=[%s「（])' % (KANA_KANJI, KANA_KANJI))
# 使わない言い回し（2026-12-29 の見直しで洗い出した物）
SAKERU = [
    '持ってく', 'ぴったり', '区切りの表', '止まりがち', '読み直', 'だと読みました', '手元', '小難しい',
    '記録から入れ', 'ふつうの言葉', '確かめていません', '試します', '返りました', '近い値でもよい',
    '便利', '強力', 'しましょう', 'ですよね', 'ぜひ',
]
# そのまま通す物（公式ヘルプのページの題・商標の決まった文）
YURUSU = [
    'VLOOKUP 関数', 'XLOOKUP 関数',
    'Microsoft、Excel は、マイクロソフト グループの企業の商標です。',
]


def moji(page):
    """ページの HTML から、読む文だけを取り出す（head・式・コードは外す）。ブロックごとに改行。"""
    m = re.search(r'<body.*?>(.*)</body>', page, re.S)
    s = m.group(1) if m else page
    s = re.sub(r'<pre\b.*?</pre>', '\n', s, flags=re.S)
    s = re.sub(r'<code\b.*?</code>', '', s, flags=re.S)
    s = re.sub(r'</(p|li|h1|h2|h3|td|th|summary|tr|ul|ol|div|nav|details|table|small)>', '\n', s)
    s = re.sub(r'<[^>]+>', '', s)
    s = html.unescape(s)
    return '\n'.join(l.strip() for l in s.split('\n') if l.strip())


def shiraberu(page):
    """決まりに合わない所の一覧（種類, 前後の文字）を返す。空なら合格。"""
    t = moji(page)
    for y in YURUSU:
        t = t.replace(y, '')
    ng = []
    for line in t.split('\n'):
        for m in KEISHIKI.finditer(line):
            ng.append(('形式名詞の漢字', line[max(0, m.start() - 8):m.end() + 6]))
        for m in WAOU.finditer(line):
            ng.append(('英数字との間の空白', line[max(0, m.start() - 8):m.end() + 8]))
        for w in SAKERU:
            if w in line:
                i = line.index(w)
                ng.append(('使わない言い回し', line[max(0, i - 8):i + len(w) + 6]))
    return ng


def kazoeru(page):
    """止めない数字。文は 。で切る。"""
    t = moji(page)
    bun = [b.strip() for b in re.split(r'(?<=。)', t.replace('\n', '')) if b.strip().endswith('。')]
    # 文末の5字（「なります。」「されます。」など）が3回続く所。「ます。」だけの一致は数えない
    matsu = [re.sub(r'[」）]', '', b)[-5:] for b in bun]
    tsuzuki = 0
    for i in range(2, len(matsu)):
        if matsu[i] == matsu[i - 1] == matsu[i - 2]:
            tsuzuki += 1
    return {
        '公式ヘルプ': t.count('公式ヘルプ'),
        '文': len(bun),
        '20字以下の文': sum(1 for b in bun if len(b) <= 20),
        '文の平均の字数': round(sum(len(b) for b in bun) / max(1, len(bun)), 1),
        '同じ文末が3回続く所': tsuzuki,
    }


def main(argv):
    files = argv or [os.path.join(ROOT, 'index.html'), os.path.join(ROOT, 'vlookup', 'index.html')]
    bad = 0
    for f in files:
        page = io.open(f, encoding='utf-8').read()
        ng = shiraberu(page)
        print(os.path.relpath(f, ROOT) if f.startswith(ROOT) else f, '合わない所', len(ng), kazoeru(page))
        for kind, mae in ng:
            print('  ', kind, '…', mae)
        bad += len(ng)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
