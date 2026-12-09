<div align="center">

<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/chozu.jpg" alt="手水(ちょうず)" width="720">

# chozu

**人が読むために作られたExcel帳票を、機械が読める構造化データに。**

*Deterministic data extraction for form-shaped Excel sheets.*

[![Python](https://img.shields.io/badge/python-3.11%2B-blue)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green)](https://github.com/KamiyaK/chozu/blob/main/LICENSE)
[![test](https://github.com/KamiyaK/chozu/actions/workflows/test.yml/badge.svg?branch=main)](https://github.com/KamiyaK/chozu/actions/workflows/test.yml)
[![Status](https://img.shields.io/badge/status-alpha-orange)](https://github.com/KamiyaK/chozu/blob/main/CHANGELOG.md)

[クイックスタート](#クイックスタート) ·
[できること](#できること) ·
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md) ·
[FAQ](#faq)

</div>

---

## chozu とは

`chozu`(手水/ちょうず)は、**表(テーブル)ではなく帳票(フォーム)**の形をした
Excelからデータを取り出すツールです。製造仕様書・検査成績書・図面表題欄のように、
ラベルの周りに値が散らばっていて `pandas.read_excel()` では読めない ―― そんな
シートが対象です。

抽出は **ランドマーク方式**。「`幅` というラベルの右2つ隣のセル」のように、
ラベルの正規表現と相対位置で値を指定します。セル番地を固定しないので、
年代や品種で微妙に揺れる様式にも1つの設定で対応できます。

```
┌─────────────┬──────┬──────┐
│ 2.台座      │      │      │      ┌─ "幅" というラベルを探す(ランドマーク)
├─────────────┼──────┼──────┤      │
│ ばね幅       │      │  6   │      │   ┌─ そこから [0, +2] のセルが値
├─────────────┼──────┼──────┤      │    │
│ 幅          │      │ 8.5  │ ◀────┘  ◀─┘   → width = "8.5"
├─────────────┼──────┼──────┤         
│ Mo線長さ     │      │ 35mm │   
└─────────────┴──────┴──────┘
```

## なぜ chozu なのか

|                              | chozu | pandas / polars | AI-OCR / LLM | RPA |
| ---------------------------- | :---: | :-------------: | :----------: | :-: |
| 帳票(非テーブル)を読める   |  ✅   |       ❌        |      ✅      | △  |
| 決定論的(毎回同じ結果)     |  ✅   |       ✅        |      ❌      | △  |
| 様式の揺れに強い             |  ✅   |       ❌        |      ✅      | ❌ |
| 取りこぼしを全件報告         |  ✅   |       ❌        |      ❌      | ❌ |
| ローカル完結(データ非送信) |  ✅   |       ✅        |      ❌      | △  |
| 設定をテキストで版管理       |  ✅   |       ―        |      ❌      | ❌ |

寸法や規格値の転記に「たぶん合っている」は使えません。chozu は
**同じ入力なら必ず同じ出力**を返し、拾えなかった項目は隠さず全件レポートします。

## クイックスタート

PyPI からインストールします(Python 3.11 以上)。

```bash
pip install chozu
```

同梱サンプルを試す場合は、リポジトリを取得してからインストールします。

```bash
git clone https://github.com/KamiyaK/chozu.git
cd chozu
pip install .
```

同梱サンプルで動作を確認できます。`examples/realistic_sample.xlsx` は、
表記ゆれ・全角半角の混在・空白・ゴミ・結合セルをわざと入れた架空の製造仕様書です
(下のスクリーンショットもこのサンプルです)。

```bash
# 1. 抽出する — CSVが出力される
chozu extract examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml

# 2. 結果を目で確かめる — 色分けHTMLをブラウザで開く
chozu preview examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml --sheet 仕様_B202 -o preview.html
```

`out/output_SPEC.csv` が構造化データ、`out/output_SPEC_ng.csv` が非検出項目の
レポートです。4シートのうち、記入漏れのあるシート(仕様_B202)の幅と追加試験が
NG2 として報告されます。設定の書き方は `examples/realistic_sample.toml` の
コメントを、最小の例は `examples/sample.toml` を見てください。

Pythonから使う場合:

```python
import chozu

result = chozu.extract_workbook(
    "examples/realistic_sample.xlsx", "SPEC",
    toml_path="examples/realistic_sample.toml",
)
for row in result.rows:      # 1シート = 1行
    ...
print(len(result.ngs))       # 拾えなかった項目の件数
```

## できること

<table>
  <tr>
    <td><img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/source-excel.png" alt="入力: 表記ゆれ・空白・ゴミだらけの帳票"></td>
    <td><img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/preview.png" alt="プレビュー: 拾ったセルを色分け表示したHTML"></td>
  </tr>
  <tr>
    <td align="center"><sub>入力 ― 表記ゆれ・空白・ゴミ入りの帳票</sub></td>
    <td align="center"><sub>プレビュー ― どのセルから何を拾い、何が欠けているか</sub></td>
  </tr>
</table>

- **抽出** — 1ブック / フォルダ一括 / 複数ブックの結合出力
  `chozu extract "./in/*.xlsx" SPEC --merge`
- **プレビュー** — どのセルから何を拾ったかを色分け表示。サーバ不要の単一HTML。
  値は緑、必須NG(NG2)は赤、任意NG(NG12)は淡い赤で区別し、セクション見出しには
  OK/NG件数のバッジが付きます。NG(非検出)の原因や「惜しい」候補もその場で提示。
  出力対象は NGのみ / UNUSEDのみ / NG+UNUSED / 全シートから選べます
- **設定の雛形生成** — 帳票から設定TOMLの叩き台を自動生成。代表1枚に印を
  付ける「教師シート」方式にも対応
  `chozu init 新様式.xlsx --annotated 教師.xlsx -o 新様式.toml`
- **設定の検証・整形** — 構文・正規表現・タイプミスを実行前に検出
  `chozu check 設定.toml` / `chozu fmt 設定.toml`
- **GUI** — 画面からバッチ実行・進捗表示・オプション切替に加えて、
  実行前の設定検証、NG/UNUSEDダッシュボード(グラフ・カバレッジ・絞り込み・
  セクション別分割)、過去結果との差分ビューまで**すべて画面内で完結**します
  (ブラウザや外部ソフトは不要)
  `chozu ui`

<table>
  <tr>
    <td><img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/ui-main.png" alt="GUI: メイン画面"></td>
    <td><img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/ui-dashboard.png" alt="GUI: NG/UNUSEDダッシュボード"></td>
  </tr>
  <tr>
    <td align="center"><sub>GUI ― プレビューHTMLは「プレビューHTML」で出力対象を選ぶと生成</sub></td>
    <td align="center"><sub>ダッシュボード ― 弱いルール・取りこぼしを特定</sub></td>
  </tr>
</table>

すべてのコマンドと設定ファイルの書き方は **[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md)** を参照してください。

LLM/エージェントから操作する場合は **[AGENT_REFERENCE.md](https://github.com/KamiyaK/chozu/blob/main/docs/AGENT_REFERENCE.md)** を参照してください(スキーマ・JSON出力・診断手順を機械向けに凝縮したもの)。
同じ文書はパッケージに同梱されており、`chozu agent-guide` で、入っている版のものを表示できます。
画面なしで使うためのコマンド(結果のJSON出力、`dump` / `try` / `diff`)は、ユーザーガイドの 3.6 にまとめてあります。

## 取りこぼしを見つける・潰す

chozu は「拾えたもの」だけでなく「拾えなかったもの」を全件出します。
設定を育てていくための道具が一通り揃っています。

- **NGレポート** — 非検出項目(`NG1`/`NG2`/`NG11`/`NG12`)と、どのルールにも
  拾われなかった余りセル(`UNUSED`)を1件ずつ出力

  | 種別 | 意味 | 対処 |
  |---|---|---|
  | `NG1` | **必須項目**のラベルが見つからない | ラベルの正規表現・表記ゆれを確認 |
  | `NG2` | **必須項目**のラベルはあるが、値のセルが空 | 記入漏れか、相対位置のずれ |
  | `NG11` | **任意項目**のラベルが見つからない | 対処は任意 |
  | `NG12` | **任意項目**のラベルはあるが、値のセルが空 | 対処は任意 |
  | `UNUSED` | どのルールにも拾われなかった余りセル | 取りこぼしの候補 |

- **カバレッジ** — クリーンシート率(NG1/NG2の無いシートの割合)と
  必須項目充足率の2つで健康度を把握
- **ダッシュボード** — 項目別NG件数・ワーストシート・UNUSED頻出値をグラフ化し、
  どのルールが弱いかを特定。さらに「一度も当たっていないルール」「候補が複数
  あって先頭を黙って採用しているルール」「常に同じ値のルール」を名指しし、
  取りこぼしは**位置**で束ねて「毎回ここが抜けている」を可視化します
- **差分** — 設定を直す前後の `_ng.csv` を突き合わせ、悪化/改善を確認
- **柔軟な扱い** — 空欄が正常な項目は `allow_empty`、取り込む必要のない欄は
  `output = false`(列を作らずセルだけ消化)でノイズを抑制
- **設定の素性を記録** — 実行に使った設定TOMLのパス・更新日時・内容ハッシュを
  ログ・NGレポート・プレビューに刻印。「編集したはずの設定が反映されていない」
  事故に気づけます(`--timestamp` で出力名に日時を付けて履歴も残せます)
- **条件(`when`)の可視化** — 条件が成立したか、引き金が読めていたかを
  プレビューに表示。ダッシュボードでは実行全体の成立率も確認できます

## 動作環境

- Python 3.11 以上(標準ライブラリの `tomllib` を使用)
- 実行時依存は `python-calamine` のみ(Rust製の高速読み取りエンジン)
- 対応ファイル形式: `.xlsx` `.xlsm` `.xls` `.ods`(読み取りは calamine が
  対応する全形式。ただし表示形式の再現(`MODE_FORMAT`)は `.xlsx`/`.xlsm`
  のみ対応 ―― 詳細は [ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#対応ファイル形式)) 
- 整形(`chozu fmt`)は `pip install "chozu[fmt]"` で有効化
- 表示言語は日本語 / English を同梱。`i18n/locales/` に `<言語コード>.toml`
  を置けば起動時に自動認識され、翻訳を追加できます(Pythonコード不要)

## FAQ

**Q. `pandas` で読めないの?**
表になっていれば読めます。chozu が対象にするのは、表になっていない帳票 ――
1シートに1枚の仕様書があり、値がラベルの周りに散らばっている形 ―― です。

**Q. AIは使っていないの?**
chozu内では使っていません。抽出は完全にルールベースで決定論的です。
ただし設定の*雛形づくり*(`chozu init`)では推定を使います。推定結果は必ず人間が
プレビューで確認してから使う設計で、抽出エンジン本体に推定は入りません。
※ただし、ソフトウェア開発には利用しています。

**Q. データはどこかに送信される?**
いいえ。すべてローカルで処理されます。クラウドへの送信は一切ありません。

**Q. TOMLで書けない正規表現はある? `\s` や `(` はどう書く?**
正規表現の機能で書けなくなるものはありません(パターンはそのまま
Python の `re` へ渡ります)。注意が要るのは `\` の書き方だけです。
正規表現は **リテラル文字列(シングルクォート)** で書くのが安全です ――
`mark = '品\s*番'` のように `\` をそのまま書けます(ダブルクォートだと
`\s` がTOMLのエスケープと衝突してエラーになります)。丸括弧 `()` は
そのまま書け、文字としての `(` を狙うときだけ正規表現側で `\(` とします
(例 `'\(株\)'`)。詳細は
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#正規表現とtomlの引用符)へ。

**Q. 日本語と英語以外でも使える?**
はい。`chozu/i18n/locales/` に `ja.toml` をコピーして翻訳した
`<言語コード>.toml` を置くだけで、起動時に自動で認識されます。未訳のキーは
日本語へフォールバックするので、部分的な翻訳から始められます。詳細は
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#多言語対応)を参照してください。

**Q. 「chozu」の意味は?**
手水(ちょうず)―― 参拝の前に手を清める作法から。データベースに入れる前に
データを清める、という含意です。

## 変更履歴

現在はアルファ版(0.x)です。0.x のあいだは、設定TOMLの書き方やCLIのオプションが
変わることがあります。変更点は [CHANGELOG.md](https://github.com/KamiyaK/chozu/blob/main/CHANGELOG.md) にまとめています。
業務で使うときは、バージョンを固定してインストールしてください
(例: `pip install "chozu==0.25.2"`)。

## ライセンス

MIT License. 詳細は [LICENSE](https://github.com/KamiyaK/chozu/blob/main/LICENSE) を参照。
