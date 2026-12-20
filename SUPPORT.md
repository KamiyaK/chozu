# サポートについて / Support

不具合の報告や要望は、とても助かります。ありがとうございます。
Reports and ideas really help — thank you.

chozu は、個人が空き時間で開発しています。**返事や修正の時期は約束できません。**
催促があっても、対応の順番は変えません。

chozu is developed by an individual in spare time. **No response or fix time is
promised.** Reminders do not change the order in which things are handled.

## 連絡のしかた / How to reach us

- 不具合・要望は **GitHub の Issue** でお願いします。メールや DM では受け付けません。
  Please use **GitHub Issues** for bugs and requests. Email and direct messages are not accepted.
- Issue には `chozu report 帳票.xlsx --toml 設定.toml -o report.md` で作った
  **report.md の中身だけ**を貼ってください(画面の表示はコピーしないでください)。
  セルの値・シート名・ファイル名・設定の中身・項目名は含まれないので、社内の帳票でもそのまま貼れます。
  Paste **only the content of report.md** made by
  `chozu report your.xlsx --toml your.toml -o report.md` (not the terminal output).
  It contains no cell values, sheet or file names, config content or field names.
- 社外に出せない値が入った帳票は添付しないでください。値を差し替えたサンプルを使ってください。
  Do not attach workbooks with confidential values; use samples with the values replaced.
- やり取りは[行動規範](CODE_OF_CONDUCT.md)に沿ってお願いします。
  Please follow the [code of conduct](CODE_OF_CONDUCT.md).

## 使ってみた感想・質問 / Feedback and questions

不具合でも要望でもない、使ってみた感想や質問は
[Discussions](https://github.com/KamiyaK/chozu/discussions) にお願いします。
「どこで詰まったか」「どの表示が分かりにくかったか」のような声が、いちばん役に立ちます。
書き方の例はピン留めの投稿にあります。

Impressions and questions that are neither bugs nor requests go to
[Discussions](https://github.com/KamiyaK/chozu/discussions). "Where did you get stuck?" and
"which display was confusing?" help the most. See the pinned post for an example.

## 報告の前に / Before reporting

1. `chozu check 設定.toml` を実行して、指摘が出ていないか見てください。
   Run `chozu check config.toml` and look at any findings.
2. `chozu preview` で、値をどのセルから取ったか見てください。
   Look at where each value came from with `chozu preview`.
3. 下の「よくある勘違い」に当てはまらないか見てください。
   Check the common misunderstandings below.

## よくある勘違い / Common misunderstandings

正常な動作ですが、不具合に見えやすいものです。
These are working as intended, but often look like bugs.

| 起きること / What you see | 理由と対処 / Why, and what to do |
|---|---|
| `幅` が `幅公差` の値を取る / `幅` picks up the value of `幅公差` | 目印は先頭からの照合です。`幅$` と末尾を固定します(`chozu check` が警告します) / Landmarks match from the start; anchor with `幅$` |
| 文字列で書かれた日付が、日付に変換されない / Dates written as text are not converted | 文字列は日付として解釈せず、書かれたとおり出します / Text is never parsed as a date; it is output as written |
| UNUSED がたくさん出る / Many UNUSED cells | どのルールも拾わなかったセルの報告で、エラーではありません。取りこぼしの候補です / Cells no rule picked up; candidates for misses, not errors |
| 値の申告(紫の三角)が出る / Value notices (purple triangles) | エラーではなく、日付への変換や書式の再現などを知らせるものです / Not errors: reports of conversions such as dates or formats |
| `range` の値の前後に空白が残る / `range` values keep surrounding spaces | `range` は値を整えません。必要なら `value_replacements` で整えます / `range` does no cleanup; use `value_replacements` |
| 非表示のシートも処理される / Hidden sheets are processed | 仕様です。除くときは `skip_sheets` に書きます / By design; list them in `skip_sheets` |
| .xls / .ods で表示形式が再現されない / Number formats are not reproduced in .xls / .ods | これらの形式は書式を読めません(`format-unavailable` で申告します) / These formats have no readable number formats |

もっと詳しくは [ユーザーガイドの「対応状況と既知の制限」](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#対応状況と既知の制限)
を見てください。
See the [user guide (Japanese)](https://github.com/KamiyaK/chozu/blob/main/docs/USER_GUIDE.md#対応状況と既知の制限) for details.
