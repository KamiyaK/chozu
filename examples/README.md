# 同梱サンプル

どれも架空の帳票です。社名・品番・数値に実在のものはありません。

| ファイル | 内容 |
|---|---|
| `realistic_sample.xlsx` | 現場の帳票に近い製造仕様書(4シート)。表記ゆれ・全角半角の混在・空白・ゴミ・意味のない結合セル・行数の変わる明細・記入漏れをわざと入れてある |
| `realistic_sample.toml` | 上の帳票を読むための設定(プロファイル `SPEC`)。各ルールにコメント付き |
| `make_realistic_sample.py` | `realistic_sample.xlsx` を作り直すスクリプト。`python make_realistic_sample.py 123` のようにシード値を渡すと、別のばらつき方の帳票ができる |
| `sample.xlsx` / `sample.toml` | 最小の例(プロファイル `SAMPLE`)。設定の骨組みだけを見たいとき用 |
| `make_sample.py` | `sample.xlsx` を作り直すスクリプト |

## 試し方

リポジトリの一番上で実行します。

```bash
chozu check examples/realistic_sample.toml
chozu extract examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml
chozu preview examples/realistic_sample.xlsx SPEC --toml examples/realistic_sample.toml --sheet 仕様_B202 -o preview.html
```

NG(非検出)として出るのは次の4件だけです。UNUSED(どのルールにも使われなかったセル)は、わざと撒いたゴミなのでたくさん出ます。

| シート | 項目 | NG種別 | 理由 |
|---|---|---|---|
| 仕様_A101 | 追加試験 | NG11 | 標準品なので欄が無い(任意項目) |
| 仕様_A102 | 追加試験 | NG11 | 同上 |
| 仕様_B202 | 幅 | NG2 | 記入漏れ |
| 仕様_B202 | 追加試験 | NG2 | 特殊品なのに記入漏れ(特殊品だけ必須) |

出力に残る全角混じりの値や前後の空白(例: `Ｐ－01`)は、chozuは手を加えません。決定的に「拾う」までがchozuの役目です。

## 見出しの照合

`section_headers` は、セルの文字が完全に一致したときだけ見出しとして扱います(正規表現ではありません)。このサンプルは見出しの途中にも空白やタブが入るため、`header_match = "ignore_space"` で空白類をすべて無視して比べています。これを外すと、12個の見出しのうち11個が見つからなくなります(`scan_missing_sections = true` で、前後の見出しの間を探して救済することもできますが、救済された範囲は前後と重なるので、見つけられるなら見つける方が確実です)。
