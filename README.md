# 公式が読める

公式ヘルプの小難しい説明を、ふつうの言葉と1つの例で読み直すサイトです。

個人が作っている非公式の解説です。Microsoft とは関係がありません。
Microsoft、Excel は、マイクロソフト グループの企業の商標です。

## 書き方の決まり

- 公式ヘルプの文章は写さない。引くのは、関数の構文、引数の呼び名、見出しの短い言葉まで
- 例の表と式は自分で作る。公式ヘルプの画面の写し・ロゴ・アイコンは使わない
- 式と結果は、実際の Excel で計算した記録（`kensho/`）からだけ入れる。手で結果を書かない
- 確かめていない事は「確かめていない」と書く
- 公式ヘルプへのリンクを、ページの最初に置く

## 作り方

```
python -X utf8 tools/kensho_vlookup.py   # 式を Excel で計算して kensho/vlookup.json に残す（Windows と Excel が要る）
python -X utf8 build.py                  # src/ と kensho/ から index.html と vlookup/index.html を作る
```

`build.py` は、本文の言い切りが記録の結果と合わない時に止まります。
別の版の Excel で記録を取り直した時は、本文を結果に合わせて書き直します。

## 中身

| 場所 | 何 |
|---|---|
| `src/` | 本文（`*.body.html`）と、ページの枠（`_layout.html`） |
| `kensho/` | Excel で計算した式と結果の記録 |
| `tools/` | 記録を取る道具 |
| `assets/` | 見た目（CSS） |
| `index.html`・`vlookup/` | 公開するページ（`build.py` が作る。手で直さない） |
