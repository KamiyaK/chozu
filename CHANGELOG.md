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

### 追加(Issue の受け付け)
- `chozu report`: Issue に貼る報告を出す(chozu・Python・python-calamine の版、OS、帳票の形式とシート数、
  1904年日付システムかどうか、check の指摘コードの件数、NG・UNUSED・値の申告の件数)。セルの値・シート名・ファイル名・
  設定の中身・項目名は出さない(項目名は `--rules` のときだけ)
- Issue の様式(不具合・要望、日英併記)、`SUPPORT.md`(よくある勘違い)、`CODE_OF_CONDUCT.md`(Contributor Covenant 2.1)

### ドキュメント(直し漏れ)
- USER_GUIDE: `mode = "format"` の警告の表を、値の申告(#26)と色・配置の扱い(#29)に合わせた。
  `check` の正規表現の警告、読める形式(xls / ods)、`mode = "format"` の旧表現を直した。
  extract の表から `--suggest`(preview だけのオプション)を外し、`--format` / `--fail-on` を追加。preview の表に `--suggest` / `--lang`
- AGENT_REFERENCE: `when` が比べる値の定義、range と結合セル、`"F"` と `max_row` / `max_col`、§5 の preview `--lang` と try の `--mark` など
- `tests/test_docs_consistency.py`: 文書と実装の突き合わせ(CLI オプション、値の申告の種類、check のコード、古い表現)
- AGENT_REFERENCE の冒頭に、作業ごとに先に読む節の案内(設定づくりは §9 → §3 → §10)
- USER_GUIDE: check / formats / dump / try / diff にもオプション表を追加し、突き合わせテストの対象に含めた。
  `column` / `output_columns` の翻訳の説明、正規表現の例をそろえた。README(日英)に「`幅` は `幅公差` にも当たるので `幅$`」を追加

### 変更(出力が変わる)
- `mode = "format"`: 色・配置・ロケールだけの指定(`[Red]`、`_ `、`*-`、`[$-411]`)を取り除いてから書式を判定する。
  `0.0_ ` の `10` は `10.0`、`[Red]#,##0` の `1234` は `1,234` と、Excel の表示どおりに出る(以前は素の値で
  `format-not-applied` を申告していた)。`0_ ` のような整数丸めだけの書式は従来どおり素の値。
  実帳票 1892 シートで対象は 24 セル

### 修正(申告の正確さ)
- 1904年日付システムのブック: 日付の書式が無い数値を `mode = "date"` で日付にするとき、1904-01-01 を基準にする
  (以前は1900年基準で、4年ずれていた)。`date-serial-1900` は出さない。`chozu formats` も同じ
- 書式の1つ目のセクションが `0` だけ(`0;-0;"-"` など)でも、負の値・0 のときに `format-partial` を出す

### ドキュメント
- 英語版 README(`README.en.md`)を追加。PyPI のページは英語版にし、日本語版と相互にリンクする
- AI に設定づくりを頼むときの依頼文を追加(`docs/ai_request_template.md` / `.en.md`)。README からリンクする。
  欄は質問の形で、【必須】は帳票の種類とサンプルの2つだけ(【任意】は空なら AI が判断)。手順に `dump --list` と、
  シートが多いときは代表を見ることを追加。返してほしいものにプレビュー HTML の保存先
- 日本語 README に「値の申告」の項目を追加

### 追加(書式の申告)
- 値の申告に `format-not-applied`(`mode = "format"` で再現できない書式なので素の値を出した:指数・分数・条件付き、
  リテラルの無い通貨記号・色・配置指定)と `format-partial`(一部だけ再現した:引用されていない通貨記号や `[$¥-411]`、
  2つ目の数値が落ちた/負の値なのに負の数用のセクションを使わなかった など)を追加。`note` に元の書式。
  ログ・実行結果の JSON・トレース・プレビューに出る。出力する値は変わらない
- 再現するかどうかの判断を `core.format_plan()` の1か所にまとめた(`should_apply_format()` はその結果を返す)
- 申告の対象になる書式も読み取り時に残すようにしたので、`dump --formats` の `fmt` に出る書式が増える
- `tools/count_format_notices.py`: 実帳票で書式の申告が何件出るかを数える調査用スクリプト(パッケージには含めない)
- `tools/count_range_overflow.py`: 終わりの行を数字で決めた `range` の直下に何が続くかを数える調査用スクリプト。
  件数だけを出し、値・名前は出さない(パッケージには含めない)

### 互換性のある変更(出力が変わる)
- 真偽値のセルを Excel の表示どおり `TRUE` / `FALSE` で出力する(以前は `True` / `False`)。
  CSV・NG CSV・トレース・プレビュー・`dump` で共通。文字列セルの `"TRUE"` と同じ見た目になる。
  `mark` / `when` / `value_replacements` で `True` / `False` と書いていた設定は `TRUE` / `FALSE` に直す必要がある

### 変更(formats)
- `chozu formats`: 日付・時刻の書式の例(`current`)を、抽出が実際に出す値にした(`46113` → `2026-04-01`、
  日付時刻・時刻・経過時間も同様。1904年日付システムにも対応)。`samples` / `raw` はシリアル値のまま。
  日付にできない例は、値の申告と同じ種別名を `notices` に添える。分類に「日付時刻書式」「経過時間書式」を追加し、
  和暦の理由文を今の抽出結果に合わせた。日付の行も `changes` が真になるため、`formatted_cells` の件数が増える

### Changed
- `init`: whitespace inside labels becomes `\s*`; headers with stray spaces are written without them plus `header_match = "ignore_space"`; symbol-only or value-like labels (`★`, `?`, `P-01`) are emitted as commented-out low-priority rules.
- AGENT_REFERENCE: fixed the stale `mode = "date"` gotcha (now points to value notices); decision cards offer only options chozu can do; UNUSED stays reported unless the human calls a group noise; updated the `init` notes.

### 追加
- プロファイルのキー `header_match`。`"ignore_space"` にすると、`section_headers` の照合で途中の空白類
  (半角・全角の空白、タブ、セル内改行)をすべて消してから比べる。既定の `"exact"` では今までと同じ。
  同梱の realistic_sample はこれを使い、12個の見出しがすべて見つかるようになった(以前は11個を
  `scan_missing_sections` で救済していた)
- プレビューHTMLに値の申告を表示。申告のあるセルの右上に紫の三角を付け、マウスを乗せると
  種別・説明・元の値→出した値・補足を出す(同じセルの申告は全部)。サイドバーに合計と種別ごとの件数、
  セクションとルールの行に件数を出し、件数のタグをクリックすると該当セルへ順に移動する
- `chozu preview --notices` / `which="notices"`: 値の申告のあるシートだけを出す

### ドキュメント
- AGENT_REFERENCE: AI が設定を作るときの「人への引き渡し」を追加(取得元セルの表は値をそのまま写す、
  意味の判断は判断カードで最大5件程度、答えが来るまでは仮定を TOML コメントとカードの両方に残す)。
  あわせて、range の値は前後の空白も整えないこと、数値の範囲の終わりを超えた行は黙って欠けること、
  value_replacements は正規化前の値に当たること、見出しが見つからないと見出しのセルが UNUSED に出ること、
  init の雛形の既知の弱点、文字列の日付は解釈しないことを追記

### 追加
- **値の申告**: 値を取り出すときに黙って通してはいけないことを、NG とは別に申告するようにした。
  ログにはルールと種類ごとに1行(件数つき)、実行結果の JSON(`coverage.notices` / `totals.notices`)と
  トレース(`rules[].notices`)に件数と対象のセルを出す。種類は `date-from-number` / `date-serial-1900` /
  `date-unconvertible` / `date-bool` / `date-time-only` / `format-date` / `format-unavailable`
- AGENT_REFERENCE に設定のキーがすべて載っているかを確かめるテスト

### 変更
- `mode = "date"` で日付として表せない値(負・巨大な数値、TRUE/FALSE)は、変な日付や数字の列を
  出さずに**空にする**(必須なら NG2、任意なら NG12)。日付の書式が付いていない数値は、これまでどおり
  変換するが申告する
- 日付・時刻の書式に `mode = "format"` を使ったときの警告を、実際の出力(日付の形)に合わせた。
  ルールと書式の組ごとではなく、ルールごとに件数をまとめて出す
- AGENT_REFERENCE: `schema_version` が無いときは警告で v4 扱い、という実際の動作に記述を合わせた

### ドキュメント
- USER_GUIDE に「対応状況と既知の制限」を追加(形式 × 機能の表、`mode = "format"` が再現する範囲と
  しない範囲、警告や NG が出ない既知のケース)。古くなっていた表示形式の説明(v3 の書き方を含む)と、
  `chozu formats` の分類の説明を、今の実装に合わせた
- AGENT_REFERENCE にも同じ内容(再現しない書式の表、警告が出ないケース)を追記

### 修正
- 英語表示の細部(`formats` の理由のかっこの前の空白、`try` などの単数・複数)

### 追加
- ログ・エラーメッセージ・`--help`・`check` の指摘・各コマンドの結果表示を英語でも出せるようにした。
  どのコマンドでも `--lang ja/en` が使え、省略時は環境変数 `CHOZU_LANG`、それも無ければOSの言語
  (日本語なら日本語、それ以外は英語)に合わせる
- CSVの見出しとプレビュー画面は、`--lang` か `CHOZU_LANG` で明示しない限り日本語のまま
  (動かした環境で出力ファイルの中身が変わらないように)
- 英訳は `chozu/i18n/messages/en.toml`(日本語の原文をキーにする方式)

### 追加
- 同梱サンプルに、現場の帳票に近い `examples/realistic_sample.xlsx` と設定 `realistic_sample.toml`、作り直し用の `make_realistic_sample.py` を追加。README のスクリーンショットと同じサンプル
- `examples/README.md`(サンプルの説明と、出るはずのNG一覧)

### ドキュメント
- README のクイックスタートを、現場風サンプルを使う手順に変更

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
