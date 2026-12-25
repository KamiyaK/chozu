<div align="center">

<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/chozu.jpg" alt="手水(ちょうず)" width="720">

# chozu

**人が読むために作られたExcel帳票を、機械が読める構造化データに。**

*Deterministic data extraction for form-shaped Excel sheets.*

**マウスで操作できる画面(GUI)付き。** `pip install chozu` のあと、`chozu ui` で開きます。<br>
コマンド(CLI)と Python からも使えます。

[![Python](https://img.shields.io/badge/python-3.11%2B-blue)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green)](https://github.com/KamiyaK/chozu/blob/main/LICENSE)
[![test](https://github.com/KamiyaK/chozu/actions/workflows/test.yml/badge.svg?branch=main)](https://github.com/KamiyaK/chozu/actions/workflows/test.yml)
[![Status](https://img.shields.io/badge/status-alpha-orange)](https://github.com/KamiyaK/chozu/blob/main/CHANGELOG.md)

[まず触ってみる](#まず触ってみる5分) ·
[コマンドで使う](#コマンドで使う) ·
[できること](#できること) ·
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md) ·
[FAQ](#faq) ·
[English](https://github.com/KamiyaK/chozu/blob/main/README.en.md)

</div>

---

<div align="center">
<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/ui-main.png" alt="chozu のデスクトップ画面(GUI)。設定とファイルを選んで「実行」を押す" width="640"><br>
<sub>① 設定TOML、② ファイル、③ プレビューHTML を選んで ④ 実行</sub>
</div>

## どこから始める?

| やりたいこと | 入口 | 行き先 |
|---|---|---|
| まず触って、何ができるか知りたい | 画面(GUI) | [まず触ってみる](#まず触ってみる5分) |
| 自分の帳票用の設定を作りたい | AI に頼む | [設定づくりを AI に頼む](#設定づくりを-ai-に頼む) |
| 結果が合っているか確かめたい | 画面(GUI)のプレビュー | [取りこぼしを見つける・潰す](#取りこぼしを見つける潰す) |
| 毎月・大量に回したい | コマンド(CLI) | [コマンドで使う](#コマンドで使う) |

おすすめの順番は、**画面で触る → AI に設定を作ってもらう → 画面のプレビューで確かめる →
コマンドで定期実行** です。コマンドに慣れている人は、どこから始めても構いません。
<sub>AI や自作の道具から chozu を動かす技術者向けに、機械向けの説明書
[AGENT_REFERENCE.md](https://github.com/KamiyaK/chozu/blob/main/docs/AGENT_REFERENCE.md) もあります(AI が読むためのものです)。</sub>

## まず触ってみる(5分)

説明を読むより、GUIで一度動かすのが早いです。架空の製造仕様書(表記ゆれ・
全角半角の混在・空白・ゴミ・結合セル入り)から値を抜き出してみます。

**1. インストールとサンプルの取得**(Python 3.11 以上)

```bash
pip install chozu
git clone https://github.com/KamiyaK/chozu.git    # サンプルを使うため
```

Git が無い場合は、GitHub の「Code → Download ZIP」で取得して展開しても構いません。

**2. GUIを起動**

```bash
chozu ui
```

**3. 画面で操作**

| | 操作 | 選ぶもの |
|---|---|---|
| ① | 「設定TOML」の **参照...** | `chozu/examples/realistic_sample.toml` |
| ② | **ファイル追加...** | `chozu/examples/realistic_sample.xlsx` |
| ③ | 「プレビューHTML」 | **NGシートのみ** |
| ④ | **実行** | ― |

数秒で状態が「完了」になり、「出力先」(既定は `chozu ui` を起動したフォルダの `out`)に次のファイルができます。

- `output_SPEC.csv` ― 抜き出した値(1シート = 1行)
- `output_SPEC_ng.csv` ― 拾えなかった項目の一覧
- `preview/` ― どのセルから何を拾ったかを色分けしたHTML(ブラウザで開く)

**4. 結果を見る**

- **ダッシュボード** ボタン ― NGの内訳、項目別・シート別のNG件数、カバレッジ
- `preview/` のHTML ― 水色が拾えた値、赤の斜線が記入漏れ(必須項目の値が空)。
  このサンプルでは、シート「仕様_B202」の幅と追加試験が赤の斜線になります

<div align="center">
<img src="https://raw.githubusercontent.com/KamiyaK/chozu/main/docs/images/ui-dashboard.png" alt="GUI: NG/UNUSEDダッシュボード" width="560"><br>
<sub>ダッシュボード ― 取りこぼしと弱いルールが分かる</sub>
</div>

自分の帳票で試すときは、画面の **詳細設定** の中にある **帳票から下書きを作る...** ボタンで、
設定TOMLの下書きを作れます
(コマンドなら `chozu init 自分の帳票.xlsx -o 自分の帳票.toml`)。推測が入っているので、
続けて出る「プレビューで確かめる」で答え合わせをしてから使ってください。
書き方は `examples/realistic_sample.toml` のコメントと
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md)を見てください。

> `chozu ui` で `No module named 'tkinter'` と出るときは、Python に tkinter が入っていません。
> Windows は python.org のインストーラー(「tcl/tk and IDLE」にチェック)、
> Ubuntu などは `sudo apt install python3-tk` で入ります。

**次は:** 自分の帳票で使うなら → [設定づくりを AI に頼む](#設定づくりを-ai-に頼む)
(AI を使えないときは、上の **帳票から下書きを作る...** から)

## chozu とは

`chozu`(手水/ちょうず)は、**表(テーブル)ではなく帳票(フォーム)**の形をした
Excelからデータを取り出すツールです。製造仕様書・検査成績書・図面表題欄のように、
ラベルの周りに値が散らばっていて `pandas.read_excel()` では読めない ―― そんな
シートが対象です。

抽出は **ランドマーク方式**です。「`幅` というラベルの2つ右のセル」のように、
ラベルの正規表現と、そこからの相対位置で値を指定します。正規表現はセルの文字の
先頭から照合するので、下の図の `ばね幅` は `幅` に当たりません。逆に `幅` は
`幅公差` のように後ろに文字が続くセルには当たるので、そのときは `幅$` と末尾を
固定します(`chozu check` が警告します)。セル番地を
固定しないので、年代や品種で少しずつ違う様式にも1つの設定で対応できます。

```
┌─────────────┬──────┬──────┐
│ 2.台座      │      │      │      ┌─ "幅" というラベルを探す(ランドマーク)
├─────────────┼──────┼──────┤      │
│ ばね幅       │      │  6   │      │   ┌─ そこから [0, +2] のセルが値
├─────────────┼──────┼──────┤      │    │
│ 幅          │      │ 8.5  │ ◀────┘  ◀─┘   → width = "8.5"
├─────────────┼──────┼──────┤
│ 全長        │      │ 35mm │
└─────────────┴──────┴──────┘
```

## なぜ chozu なのか

|                              | chozu | pandas / polars | AI-OCR / LLM | RPA |
| ---------------------------- | :---: | :-------------: | :----------: | :-: |
| 帳票(非テーブル)を読める   |  ✅   | △ セル位置を書けば |      ✅      | ✅ |
| 決定論的(毎回同じ結果)     |  ✅   |       ✅        |      △ 保証なし | ✅ |
| 様式の揺れに強い             |  ✅   |       ❌        |      ✅      | ❌ |
| 取りこぼしを全件報告         | ✅ 標準 |    △ 自作      |      ❌      | △ 自作 |
| ローカル完結(データ非送信) |  ✅   |       ✅        | △ たいてい送信 | ✅ |
| 設定をテキストで版管理       |  ✅   |     ✅ コード    |      ―       | △ 製品による |

どれも工夫すれば近いことはできます。chozu は、様式が揺れても毎回同じ結果を出し、
取りこぼしを全件報告する仕組みを、最初から持っています。

寸法や規格値の転記に「たぶん合っている」は使えません。chozu は
**同じ入力なら必ず同じ出力**を返し、拾えなかった項目は全件レポートします。

## コマンドで使う

GUIと同じことはコマンドでもできます(大量処理や定期実行向け)。
[まず触ってみる](#まず触ってみる5分)で取得したリポジトリの一番上で実行します。

```bash
# 1. 抽出する — CSVが出力される
chozu extract examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml

# 2. 結果を目で確かめる — 色分けHTMLをブラウザで開く
chozu preview examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml --sheet 仕様_B202 -o preview.html
```

`out/output_SPEC.csv` が抽出結果、`out/output_SPEC_ng.csv` が拾えなかった項目の
レポートです。記入漏れのあるシート(仕様_B202)の幅と追加試験が NG2 として
報告されます。設定の書き方は `examples/realistic_sample.toml` のコメントを、
最小の例は `examples/sample.toml` を見てください(詳しくは
[examples/README.md](https://github.com/KamiyaK/chozu/blob/main/examples/README.md))。

Pythonから使う場合:

```python
import chozu

result = chozu.extract_workbook(
    "examples/realistic_sample.xlsx", "SPEC",
    toml_path="examples/realistic_sample.toml",
)
for row in result.rows:      # 1シート = 1行(値のリスト)
    ...
print(len(result.ngs))       # 拾えなかった項目と UNUSED の件数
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
- **プレビュー** — どのセルから何を拾ったかを色分けしたHTML(1ファイル、サーバ不要)。
  値は水色、必須NG(NG2)は赤の斜線、任意NG(NG12)は淡い赤の斜線で、セクション見出しには
  OK/NG件数のバッジが付きます。NGの原因も表示し、`--suggest` を付けると
  「惜しい」候補も出します。複数シートのときは、必須NGのあるシートだけ・UNUSEDの
  あるシートだけ・その両方・値の申告のあるシートだけ・全シートのどれを出すか選べます。
  値の申告(日付変換など)のあるセルには、右上に紫の三角が付きます
- **設定の雛形生成** — 帳票から設定TOMLのたたき台を作ります。代表の1枚に印を
  付ける「教師シート」方式にも対応
  `chozu init 新様式.xlsx --annotated 教師.xlsx -o 新様式.toml`
- **設定の検証・整形** — 構文・正規表現・名前の打ち間違いを実行前に検出
  `chozu check 設定.toml` / `chozu fmt 設定.toml`
- **GUI** — 一括実行・進捗表示・オプション切替のほか、実行前の設定検証、
  NG/UNUSEDダッシュボード(グラフ・カバレッジ・絞り込み・セクション別表示)、
  過去の結果との差分まで、ブラウザや外部ソフトなしで使えます
  `chozu ui`(Windowsでコンソール窓を出さずに起動するなら `chozu-ui`)


すべてのコマンドと設定ファイルの書き方は **[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md)** を参照してください。

LLMやエージェントから操作する場合は **[AGENT_REFERENCE.md](https://github.com/KamiyaK/chozu/blob/main/docs/AGENT_REFERENCE.md)** を参照してください(設定の項目一覧・JSON出力・診断手順を機械向けにまとめたもの)。
同じ文書がパッケージにも入っていて、`chozu agent-guide` でインストール済みの版のものを表示できます。
画面なしで使うコマンド(結果のJSON出力、`dump` / `try` / `diff`)は、ユーザーガイドの 3.6 にまとめてあります。

**取り出した値の表記ゆれや単位をそろえたいとき**は、別のツール [tenugui](https://github.com/KamiyaK/tenugui)(手拭い)が
使えます。chozu の CSV をそのまま読んで、`SUS304` / `sus304` の統一や `40mm` → `40` の変換をします(`pip install tenugui`)。

### 設定づくりを AI に頼む

設定の TOML を一から書くのが一番大変なところです。AI アシスタントを使うなら、
帳票のサンプルと一緒に
[AI に頼むときの依頼文](https://github.com/KamiyaK/chozu/blob/main/docs/ai_request_template.md)
を渡してください。AI は `chozu agent-guide` を読んでから設定を作り、サンプルで試し、
サンプルだけでは決められないことを質問の一覧にして返します。
抽出そのものは決定的なままで、AI が手伝うのは設定づくりだけです。

**次は:** できた設定を画面のプレビューで確かめる([まず触ってみる](#まず触ってみる5分)の手順で、
設定とファイルを自分のものに替える)→ 毎月回すなら [コマンドで使う](#コマンドで使う)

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

- **値の申告** — 値を取り出すときに黙って通してはいけないこと(日付の書式が無い数値を
  日付にした、表示形式を再現できなかった など)を、NG とは別に知らせる。
  ログ・実行結果の JSON・トレース・プレビュー(紫の三角)に出る
- **カバレッジ** — クリーンシート率(NG1/NG2の無いシートの割合)と
  必須項目充足率の2つで健康度を把握
- **ダッシュボード** — 項目別のNG件数・NGの多いシート・よく出るUNUSEDの値を
  グラフにして、弱いルールを探せます。「一度も当たっていないルール」「候補が
  複数あって最初のものを黙って採っているルール」「いつも同じ値のルール」も
  一覧にし、取りこぼしはセルの**位置**ごとにまとめて「毎回ここが抜けている」を
  見せます
- **差分** — 設定を直す前後の `_ng.csv` を突き合わせ、悪化/改善を確認
- **ノイズを減らす** — 空欄で正常な項目は `allow_empty`、取り込まなくてよい欄は
  `output = false`(列は作らず、セルを「使用済み」にするだけ)で、NGやUNUSEDに
  出なくなります
- **設定の素性を記録** — 実行に使った設定TOMLのパス・更新日時・内容ハッシュを
  ログ・NGレポート・プレビューに刻印。「編集したはずの設定が反映されていない」
  事故に気づけます(`--timestamp` で出力名に日時を付けて履歴も残せます)
- **条件(`when`)の可視化** — 条件が成立したか、引き金が読めていたかを
  プレビューに表示。ダッシュボードでは実行全体の成立率も確認できます

## 動作環境

- Python 3.11 以上(標準ライブラリの `tomllib` を使用)
- 実行時に必要なのは `python-calamine`(Rust製の読み取りライブラリ)だけ
- 対応ファイル形式: `.xlsx` `.xlsm` `.xls` `.ods`。ただし表示形式の再現
  (`mode = "format"`)は `.xlsx` / `.xlsm` だけです
  ([詳細](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#対応状況と既知の制限))
- 整形(`chozu fmt`)を使うときは `pip install "chozu[fmt]"`
- 表示は日本語と英語。GUI・ログ・エラー・ヘルプは `--lang ja/en` か環境変数
  `CHOZU_LANG` で切り替えられ、指定しなければOSの言語に合わせます(CSVの見出しは
  明示しない限り日本語)。翻訳の追加方法は下の FAQ を参照

## FAQ

**Q. `pandas` で読めないの?**
表になっていれば読めます。chozu が対象にするのは表になっていない帳票、つまり
1シートに1枚の仕様書があり、値がラベルの周りに散らばっている形です。

**Q. AIは使っていないの?**
chozu の動作には使っていません。抽出は完全にルールベースで、決定論的です。
設定の雛形づくり(`chozu init`)と `--suggest` の候補表示だけは、文字列の
並びや似ている度合いからの推定(AIではない)を使います。推定の結果は人が
プレビューで確かめてから設定に入れる前提で、抽出そのものには入りません。
なお、chozu の開発にはAIを使っています。

**Q. データはどこかに送信される?**
いいえ。すべて手元のPCで処理し、外部への送信はありません。ただし、出力の CSV やプレビューには
帳票の値がそのまま入っています。人や AI に渡す前に
[機密の守り方](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#8-機密の守り方)を見てください。

**Q. TOMLで書けない正規表現はある? `\s` や `(` はどう書く?**
ありません。パターンはそのまま Python の `re` に渡ります。気をつけるのは `\` の
書き方だけで、正規表現は **シングルクォート(リテラル文字列)** で書いてください。
`mark = '品\s*番'` のように `\` をそのまま書けます。ダブルクォートで書くと、
`\s` がTOMLのエスケープとみなされてエラーになります。丸括弧 `()` はそのまま
書けます。文字としての `(` を探すときだけ、正規表現の書き方で `\(` とします
(例 `'\(株\)'`)。詳細は
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#正規表現とtomlの引用符)へ。

**Q. 日本語と英語以外の表示にできる?**
できます。インストール先の `chozu/i18n/locales/` に、`ja.toml` をコピーして
翻訳した `<言語コード>.toml` を置くと、起動時に自動で認識されます(Pythonの
コードは不要)。訳していないキーは日本語で表示されるので、一部だけ訳しても
使えます。詳細は
[ユーザーガイド](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#多言語対応)を参照してください。

**Q. 「chozu」の意味は?**
手水(ちょうず)は、参拝の前に手を清める作法です。データベースに入れる前に
データを清める、という意味を込めています。

## 変更履歴

現在はアルファ版(0.x)です。0.x のあいだは、設定TOMLの書き方やCLIのオプションが
変わることがあります。変更点は [CHANGELOG.md](https://github.com/KamiyaK/chozu/blob/main/CHANGELOG.md) にまとめています。
業務で使うときは、バージョンを固定してインストールしてください
(例: `pip install "chozu==0.26.0"`)。

## 不具合の報告・要望

GitHub の Issue にお願いします。`chozu report 帳票.xlsx --toml 設定.toml -o report.md`
で作った report.md の中身を貼ってもらえると、原因の見当が付けやすくなります(セルの値・シート名・ファイル名・
設定の中身・項目名は含まれません)。返事や修正の時期は約束できません。詳しくは
[SUPPORT.md](https://github.com/KamiyaK/chozu/blob/main/SUPPORT.md) と
[行動規範](https://github.com/KamiyaK/chozu/blob/main/CODE_OF_CONDUCT.md)を見てください。

## ライセンス

MIT License. 詳細は [LICENSE](https://github.com/KamiyaK/chozu/blob/main/LICENSE) を参照。
