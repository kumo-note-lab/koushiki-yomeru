# 公式が読める

Excelの関数の使い方を、Microsoftの公式ヘルプをもとに、簡単な表の例で説明するサイトです。
情報システム担当者向けに、サポート終了日の一覧と、Microsoft 365の変更予定も載せています。

個人が作っている非公式の解説です。MicrosoftやAmazon Web Servicesとは関係がありません。
Microsoft、Excel、Windowsなどの製品名は、マイクロソフト グループの企業の商標です。
Amazon Web Services、AWSは、Amazon.com, Inc.またはその関連会社の商標です。

## 内容の決まり

- 公式ヘルプの文章は転載しない。引用するのは、構文、引数の名前、見出しなどの短い語句だけ
- 例の表と式は、このサイトで用意する。公式ヘルプの画面の画像、ロゴ、アイコンは使わない
- 式の結果には、Excelで計算した記録（`kensho/`）を使う
- Excelで確認していない内容は、公式ヘルプの説明として書く
- 公式ヘルプへのリンクを、ページの冒頭に置く
- 引数の日本語の名前は、Excelの表示（検索値、範囲、列番号、検索方法）に合わせる。公式ヘルプに出てくる英語の名前も並べて書く
- 確認に使ったExcelのバージョンと日付は、ページ末尾の「このページの確認環境」にまとめる

## 文の決まり

- 文体は「です・ます」
- 「こと」「とき」「もの」「ところ」は、ひらがなで書く
- 英数字と日本語の間に空白を入れない。公式ヘルプのページ名と商標の表記は、元の表記のまま書く
- 用語は、完全一致、近似一致、絶対参照、ワイルドカード、文字列、バージョンにそろえる

`tools/hyoki_check.py` が、表記と言い回しを確認します。
合わない箇所があると、`build.py` は止まります。

## 情報システム担当者向けのページの決まり

`kigen/`（サポート終了日の一覧）と `m365/`（Microsoft 365の変更予定）は、データから作ります。

- 自動で取得する相手は、[endoflife.date](https://endoflife.date/) のAPIと、Microsoft 365ロードマップの公開APIだけ。AWSのサイトは、自動で取得しない
- 画面に出す終了日は、公式ページで確認して `data/kigen.json` に書いた日付だけ
- 終了日は、取得のたびにendoflife.dateの日付と照らす。違う行は日付を出さず、「日付を確認中」と表示する
- 公開データに、台帳にない新しい版が出たら、ページに件数を出して知らせる。公式ページで日付を確認してから `data/kigen.json` に足す。載せない版は、同じファイルの `shitteiru` に名前だけを足す
- 終わった版のうち、有償の延長が続いているもの（`enchou`）は畳まずに残し、「終了」と出す
- 取得できなかったときは、前の内容を残して止まる
- 変更予定の日本語の文は、公式の英語の説明をもとにAIで書き、もとの説明と照らす。日本語の文がない予定は、件数だけを出す
- 公式の英語の説明が変わったら（`moto` の印で見分ける）、日本語の文を外して書き直す。書き直すまでは「確認し直しています」と出す
- 対象の製品や条件（Web版だけ、プレビュー版、必要なライセンスや追加の製品など）を、日本語の文から落とさない

## 作り方

```
python -X utf8 tools/kensho_vlookup.py   # 式をExcelで計算して kensho/vlookup.json に残す（WindowsとExcelが必要）
python -X utf8 build.py                  # src/ と kensho/ から index.html と vlookup/index.html を作る
python -X utf8 tools/toru.py             # 公開データを取得し、data/kigen.json の日付と照らして data/genzai.json に残す
python -X utf8 build_joushisu.py         # data/ から kigen/index.html と m365/index.html を作る
```

`build.py` は、本文の説明が記録の結果と合わないときに止まります。
別のバージョンのExcelで記録を取り直したときは、本文を結果に合わせて書き直します。

## ファイル構成

| 場所 | 内容 |
|---|---|
| `src/` | 本文（`*.body.html`）と、ページの枠（`_layout.html`・`_layout_joushisu.html`） |
| `data/kigen.json` | 公式ページで確認した終了日、確認した日、公式ページのURL |
| `data/m365.json` | 変更予定の日本語の文 |
| `data/genzai.json`・`data/rireki.json` | 取得した値と、変わった記録（`tools/toru.py` が書くので、直接は編集しない） |
| `kensho/` | Excelで計算した式と結果の記録 |
| `tools/` | 記録を取るスクリプト（`kensho_vlookup.py`）、公開データを取得するスクリプト（`toru.py`）、表記を確認するスクリプト（`hyoki_check.py`） |
| `assets/` | スタイルシートと、残りの日数を数えるスクリプト（`ato.js`） |
| `index.html`・`vlookup/` | 公開するページ（`build.py` が作るので、直接は編集しない） |
| `kigen/`・`m365/` | 公開するページ（`build_joushisu.py` が作るので、直接は編集しない） |
