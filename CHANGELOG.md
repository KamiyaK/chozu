# 変更履歴

このプロジェクトの主な変更を記録します。
書式は [Keep a Changelog](https://keepachangelog.com/ja/1.1.0/) を参考にしています。
バージョン番号は [セマンティック バージョニング](https://semver.org/lang/ja/) に従いますが、
**0.x のあいだは、マイナーバージョンが上がるときに互換性のない変更が入ることがあります。**

> **リリースの手順**: 普段のプルリクエストでは版番号を上げず、変更点を下の `[Unreleased]` に書き足す。
> リリースするときだけ、版番号を上げ(`pyproject.toml`・`src/chozu/__init__.py`・`AGENT_REFERENCE.md`(2か所)、
> README と USER_GUIDE の `chozu==x.y.z` の例)、
> `[Unreleased]` を `[x.y.z] - 日付` に書き換えるプルリクエストを出す。
> main にマージされてテストが通ると、タグ・GitHub Release・PyPI への公開が自動で行われる。

## [Unreleased]

### 出力が変わるもの
- `chozu init` と GUI の「帳票から下書きを作る...」: 項目名(CSV の列名)を `field_03` のような連番から、
  ラベルの文字(`発行日`)に変えた。同じラベルが重なったら `発行日_2`。記号だけのラベルや値に見える
  ラベルは、これまでどおり連番。**すでに作ってある設定と、その CSV の列名は変わらない**

### ドキュメント
- README(日英)の「なぜ chozu なのか」の比較表を、言い過ぎのない形に直した(pandas・LLM・RPA の評価)
- 使ってみた感想・質問の受け皿として GitHub Discussions を案内(SUPPORT.md、Issue の様式を選ぶ画面)
- README(日英)の冒頭に「どこから始める?」の表(やりたいこと → 入口)と、各入口の最後に「次は」の案内

### 追加
- GUI の「帳票から下書きを作る...」: `chozu init` と同じ設定の下書きを画面だけで作り、そのシートのプレビューと
  設定ファイル(Windows ではメモ帳)をその場で開ける。AI もコマンドも使えないときの入口
- `chozu preview --format sources`: 取得元セルの表(シート・項目・値・セル・目印・状態)を Markdown で出す。値は整えず、タブや全角空白を `\t` `\u3000` のように見える形で書く。AI への依頼の様式も、手で書き写さずこれを使うよう変更
- UNUSED の下ごしらえ: トレースの `unused[].shape` と実行結果の JSON の `ng.unused_by_shape` に、
  文字の種類だけで分けた形(`blank` / `symbol` / `value` / `text`)を出す。意味は推し量らない。
  判定は `core.text_shape()` 1か所で、`init` の「優先度低」も同じものを使う
- 値の申告 `range-truncated`: 終わりの行を数字で決めた `range` の直下に、まだ値の行が続いているとき
  (空行・ほかのルールの目印・次の見出し・「合計」などの行は除く)。補足に続く行数。`when` に関係なく出す。
  判定は `core.classify_range_next()` 1か所で、`tools/count_range_overflow.py` も同じものを使う

### 変更
- GUI の設定欄を整理: プロファイルとプレビューHTMLを表に出し、ほかは「詳細設定」にたたんだ
  (最初の画面の大きさでは、プレビューHTMLなど右側の項目が切れて見えなかった)。閉じていても、
  初期値から変えた件数をボタンに出す。各項目の働きと初期値は変わらない
- `chozu report`: 帳票や設定のファイルが無いときは `not-found` と出し、画面にも「見つかりません」と案内する
  (以前は読み取りの例外名 `SheetError` だけで、原因が分からなかった)。パスは出さない
- 内部の整理: 使われていないコードを消した(出力は変わらない)。`core.apply_rule_at()` を Python から
  直接呼んでいる場合だけ、使われていなかった引数 `used` が無くなったので外す

### 修正
- `chozu report -o` に入力と同じファイルを指定すると、帳票や設定TOMLが報告文で上書きされて
  壊れていた。書かずに止めるようにした
- `p.xlsx` と `p_ng.xlsx` をまとめて処理すると、片方の CSV が黙って消えていた
  (どちらも `output_SPEC_p_ng.csv` に書くため)。重なるときだけ後のほうに番号を付け、ログで
  知らせる。GUI の出力名も同じ。ふだんの出力名は変わらない
- `chozu report --format json` を Windows でファイルへ流すと、UTF-8 として読めないことがあった
- GUI のダッシュボードに、条件(`when`)の成立状況が出ていなかった。複数のプロファイルを
  まとめて実行したときは「[プロファイル] 条件」と分けて出す
- GUI で違うプロファイルをまとめて実行すると、様式が違うだけの普通のシートが「外れシート」に
  出ることがあった。多数派をプロファイルごとに決めるようにした
- `chozu init --annotated`: 白く塗ったセル(パレットの「白、背景1」)が注目セルになっていた
- `chozu fmt --diff`: 日本語の Windows で、日本語を含む差分を出すときに落ちるおそれがあった
- GUI の「フォルダ追加」とファイル選択の絞り込みが、対応形式の `.xls` `.ods` を拾わなかった

## [0.25.3] - 2026-12-20

**このリリースの要点: 黙って通さなくなりました。** 値を取り出すときの変換や劣化(日付への変換、
書式を再現できなかった、など)を「値の申告」として、NG とは別に知らせます。今まで気づけなかった
劣化や曖昧さが、ログ・実行結果の JSON・トレース・プレビュー(紫の三角)に出ます。

### 出力が変わるもの(下流で文字列として比べている場合は確認してください)

| 何が | 以前 | 0.25.3 |
|---|---|---|
| 真偽値のセル | `True` / `False` | `TRUE` / `FALSE`(Excel の表示どおり) |
| 配置・色の指定がある書式(`mode = "format"`) | `0.0_ ` の 10 → `10` | `10.0`(Excel の表示どおり。`[Red]#,##0` の 1234 → `1,234`) |
| 1904年日付システムのブックで、日付の書式が無い数値(`mode = "date"`) | 1900年基準(約4年ずれる) | 1904-01-01 基準 |
| `mode = "date"` で日付にできない値(負・巨大な数、TRUE/FALSE) | 変な日付や数字 | 空(必須なら NG2、任意なら NG12)+ 申告 |

- 真偽値の変更に合わせて、`mark` / `when` / `value_replacements` に `True` / `False` と書いていた設定は
  `TRUE` / `FALSE` に直してください。
- 配置・色の変更の対象は、実帳票 1892 シートで 24 セルでした。`0_ ` のような整数丸めだけの書式は従来どおり素の値です。

### 追加
- **値の申告**: 種類は `date-from-number` / `date-serial-1900` / `date-unconvertible` / `date-bool` /
  `date-time-only` / `format-date` / `format-unavailable` / `format-not-applied` / `format-partial`。
  ログにはルールと種類ごとに1行(件数つき)、実行結果の JSON(`coverage.notices` / `totals.notices`)と
  トレース(`rules[].notices`)に件数と対象のセル。書式の申告では `note` に元の書式
- **プレビューに値の申告を表示**: 申告のあるセルの右上に紫の三角。マウスを乗せると種別・説明・元の値→出した値・補足。
  サイドバー・セクション・ルールの行に件数、件数のタグをクリックすると該当セルへ順に移動。
  `chozu preview --notices` / `which="notices"` / GUI の「値の申告」で、申告のあるシートだけを出せる
  (抽出結果の `notice_sheets`)
- **`chozu report`**: Issue に貼る報告を出す(版・OS・帳票の形式とシート数・1904年日付システムかどうか・
  check の指摘コードの件数・NG / UNUSED / 値の申告の件数)。セルの値・シート名・ファイル名・設定の中身・
  項目名は出さない(項目名は `--rules` のときだけ)。`-o report.md` で UTF-8 のファイルに出す。
  失敗しても例外の種類だけを報告に収める
- **Issue の受け付け**: Issue の様式(不具合・要望、日英併記)、`SUPPORT.md`(よくある勘違い)、
  `CODE_OF_CONDUCT.md`(Contributor Covenant 2.1)
- プロファイルのキー `header_match`。`"ignore_space"` にすると、`section_headers` の照合で途中の空白類
  (半角・全角の空白、タブ、セル内改行)をすべて消してから比べる。既定の `"exact"` では今までと同じ。
  同梱の realistic_sample はこれを使い、12個の見出しがすべて見つかるようになった
- ログ・エラーメッセージ・`--help`・`check` の指摘・各コマンドの結果表示を**英語**でも出せるようにした。
  どのコマンドでも `--lang ja/en` が使え、省略時は環境変数 `CHOZU_LANG`、それも無ければ OS の言語に合わせる。
  CSV の見出しとプレビューは、`--lang` か `CHOZU_LANG` で明示しない限り日本語のまま
- 同梱サンプルに、現場の帳票に近い `examples/realistic_sample.xlsx` と設定 `realistic_sample.toml`、
  作り直し用の `make_realistic_sample.py`、`examples/README.md` を追加
- 調査用スクリプト(パッケージには含めない): `tools/count_format_notices.py`(書式の申告の件数)、
  `tools/count_range_overflow.py`(終わりの行を数字で決めた `range` の直下に何が続くか)。どちらも件数だけを出す

### 変更
- `chozu init`: ラベルの途中の空白を `\s*` にする。見出しの途中に空白がある帳票では、空白を除いた見出しと
  `header_match = "ignore_space"` を出す。記号だけ・値に見えるラベル(`★`、`?`、`P-01` など)は、
  理由を添えてコメントアウトしたルールとして出す
- `mode = "format"`: 再現するかどうかの判断を `core.format_plan()` の1か所にまとめた。
  色・配置・ロケールだけの指定は取り除いてから判定する。申告の対象になる書式も読み取り時に残すので、
  `dump --formats` の `fmt` に出る書式が増える
- 日付・時刻の書式に `mode = "format"` を使ったときの警告を、実際の出力(日付の形)に合わせ、ルールごとに件数でまとめた
- `chozu formats`: 日付・時刻の書式の例(`current`)を、抽出が実際に出す値にした(`46113` → `2026-04-01`、
  日付時刻・時刻・経過時間も同様、1904年日付システムにも対応)。`samples` / `raw` はシリアル値のまま。
  日付にできない例は、値の申告と同じ種別名を `notices` に添える。分類に「日付時刻書式」「経過時間書式」を追加。
  日付の行も `changes` が真になるため、`formatted_cells` の件数が増える。色・配置だけが付いた数値書式は「再現する書式」(`literal`)に分類する

### 修正
- 1904年日付システムのブックで `date-serial-1900` を出さない(抽出・`chozu formats` とも)
- 書式の1つ目のセクションが `0` だけ(`0;-0;"-"` など)でも、負の値・0 のときに `format-partial` を出す
- 英語表示の細部(`formats` の理由のかっこの前の空白、`try` などの単数・複数)

### ドキュメント
- **英語版 README**(`README.en.md`)。PyPI のページは英語版にし、日本語版と相互にリンクする。スクリーンショットを日英それぞれの画面で撮り直した
- **AI に設定づくりを頼むときの依頼文**(`docs/ai_request_template.md` / `.en.md`)。欄は質問の形で、【必須】は帳票の種類とサンプルの2つだけ
- AGENT_REFERENCE: 冒頭に作業ごとに先に読む節の案内、AI が設定を作るときの「人への引き渡し」(判断カードは chozu でできる選択肢だけ、
  UNUSED は人がノイズと答えるまで残す、「〇〇で始まるシートだけ」は `skip_sheets` に今ある他のシートを並べる形になり、
  後から増えた読まないはずのシートは NG / UNUSED として出る)、`when` が比べる値の定義、range と結合セル、`"F"` と `max_row` / `max_col` など
- USER_GUIDE: 「対応状況と既知の制限」、全コマンドのオプション表、`mode = "format"` の警告の表を今の実装に合わせた
- `tests/test_docs_consistency.py`: 文書と実装の突き合わせ(CLI オプション、値の申告の種類、check のコード、古い表現)

## [0.25.2] - 2026-12-08

### 追加
- PyPI への自動公開(リリース時)。`pip install chozu` でインストールできるようにした

### 削除
- 追加機能 `[ui]`(tkinterdnd2)。GUIのドラッグ&ドロップ用としていたが、実装が無く、入れても何も変わらなかった

## [0.25.1] - 2026-12-07

### ドキュメント
- インストール手順を見直し(#8)
- README に NG種別の凡例、CIのステータスバッジ、変更履歴への案内を追加(#9)
- README にスクリーンショットと見出し画像を追加(#10)

### テスト
- GitHub Actions の Windows で、Tk の起動が `invalid command name "tcl_findLibrary"` でまれに失敗する問題に対応(テスト時のみ作り直す)

## [0.25.0] - 2026-11-22

### 追加
- `max_row` / `max_col` を `[ini]` にも書けるようにした(品種ごとの既定値)(#7)

## [0.24.0] - 2026-11-22

### 追加
- 読み取る範囲の上限 `max_row` / `max_col` (#6)

### 変更
- pyproject の `license` を SPDX 形式に (#6)

## [0.23.1] - 2026-11-17

### 修正
- いじわる試験で見つかった不具合の修正 (#4)
- レビュー指摘の修正(第1弾・第2弾)(#1, #2)

### 追加
- エージェント向けCLI: 結果JSON・`dump`・`try`・`diff`・`check` の修正案・`agent-guide` (#3)
- CI: テストと、テスト合格後のタグ付け (#5)

0.23.0 以前の変更は記録していません。

[Unreleased]: https://github.com/KamiyaK/chozu/compare/v0.25.2...HEAD
[0.25.2]: https://github.com/KamiyaK/chozu/compare/v0.25.1...v0.25.2
[0.25.1]: https://github.com/KamiyaK/chozu/compare/v0.25.0...v0.25.1
[0.25.0]: https://github.com/KamiyaK/chozu/compare/v0.24.0...v0.25.0
[0.24.0]: https://github.com/KamiyaK/chozu/compare/v0.23.1...v0.24.0
[0.23.1]: https://github.com/KamiyaK/chozu/releases/tag/v0.23.1
