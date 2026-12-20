# -*- coding: utf-8 -*-
"""固定行数の range の「直下に何が続くか」を数える(調査用)。

range の終わりの行数を数字で決めている(`at = [1, 0, 5, 0]` など)ルールは、
帳票の行が想定より多いと、超えた分を黙って取りこぼす。どんな条件で申告
するかを、実帳票の件数を見てから決めるための道具。

**出すのは全体の件数だけ。** セルの値、ラベルの文字、シート名、ファイル名、
設定の中身、ルール名は出さない。ファイルごとの内訳も出さない。失敗しても
例外の種類だけを数え、トレースバックやパスは出さない。そのまま貼ってよい。

使い方:
    python tools/count_range_overflow.py 帳票.xlsx [帳票2.xlsx ...] --toml 設定.toml [--profile SPEC]
    (帳票はフォルダのグロブも可: "./in/*.xlsx")

分類(範囲の終わりの次の行。range の列の範囲だけを見る):
    空行           何も無い
    目印・見出し   ほかのルールの目印、またはセクションの見出しの行
    合計らしい     「合計」「小計」「計」「total」「sum」などで始まるセルがある
    文字あり       上のどれでもなく、文字のセルがある
    数値だけ       上のどれでもなく、数値のセルだけ
「文字あり」「数値だけ」が、取りこぼしの候補(申告の候補条件)。
"""

from __future__ import annotations

import argparse
import glob
import sys
from collections import Counter
from pathlib import Path

from chozu import core

CATS = ("空行", "目印・見出し", "合計らしい", "文字あり", "数値だけ")
CANDIDATES = ("文字あり", "数値だけ")
#: 分類は本体(core.classify_range_next)と同じものを使う。range-truncated の申告と
#: 判定がずれないように、ここで別の判定を持たない
_LABEL = dict(zip(core.RANGE_NEXT_KINDS, CATS))


def _bucket(n):
    return "1行" if n <= 1 else "2〜3行" if n <= 3 else "4行以上"


def expand_paths(args):
    """引数をファイルの一覧にする(グロブ可)。(あるファイル, 見つからなかった数) を返す。

    パスを打ち間違えたとき、0 件のまま「処理中」と出て何も分からない、を防ぐ。
    見つからなかったものの名前は出さない(数だけ)。
    """
    found, missing = [], 0
    for p in args:
        hits = sorted(glob.glob(p)) if any(ch in p for ch in "*?[") else [p]
        hits = [h for h in hits if Path(h).is_file()]
        if not hits:
            missing += 1
        found += hits
    return found, missing


def report_missing(found, missing) -> bool:
    """見つからなかったものを標準エラーに出す。1つも無ければ False(中止)。"""
    if missing:
        print(f"見つからないファイル(またはグロブ)が {missing} 件あります。パスを確かめてください。",
              file=sys.stderr)
    if not found:
        print("読むファイルがありません。", file=sys.stderr)
        return False
    return True


def count(paths, toml, profile_name):
    prof = core.load_profile(toml, profile_name)
    fixed = [r for sec in prof.rules for r in sec
             if r.mode == core.MODE_RANGE and len(r.offsets) >= 4
             and isinstance(r.offsets[2], int)]
    cats: Counter = Counter()
    runs: Counter = Counter()
    errors: Counter = Counter()
    seen = 0
    from chozu.preview import trace_sheet
    for i, path in enumerate(paths, 1):
        print(f"{i}/{len(paths)}", file=sys.stderr, flush=True)
        try:
            reader = core.WorkbookReader(path, need_formats=False,
                                         normalizer=prof.normalizer)
            sheets = [s for s in reader.sheet_names if s not in prof.skip_sheets]
        except Exception as e:
            errors[type(e).__name__] += 1
            continue
        for sheet in sheets:
            try:
                index, trace = trace_sheet(reader, prof, sheet)
            except Exception as e:
                errors[type(e).__name__] += 1
                continue
            mark_rows = {rt.chosen[0] for rt in trace.rule_traces if rt.chosen}
            mark_rows |= {start for start, _end in trace.ranges}
            for rt in trace.rule_traces:
                rule = rt.rule
                if rule not in fixed or not rt.chosen:
                    continue
                lr, lc = rt.chosen
                dr0, dc0, dr1, dc1 = rule.offsets[:4]
                c0 = lc + dc0
                c1 = lc + dc1 if isinstance(dc1, int) else index.last_col
                nxt = lr + dr1 + 1
                seen += 1
                kind, n = core.classify_range_next(index, nxt, c0, c1, mark_rows)
                cat = _LABEL[kind]
                cats[cat] += 1
                if cat in CANDIDATES:
                    runs[_bucket(n)] += 1
    return {"rules": len(fixed), "seen": seen, "cats": cats, "runs": runs,
            "errors": errors, "files": len(paths)}


def render(res) -> str:
    out = ["### range の直下の行(件数だけ)", "",
           f"- 固定行数の range ルール: {res['rules']}",
           f"- 調べた件数(ファイル × シート × ルール、目印が見つかったもの): {res['seen']}",
           f"- ファイル数: {res['files']}", "",
           "| 範囲の直下 | 件数 | 割合 |", "|---|---:|---:|"]
    seen = res["seen"] or 1
    for c in CATS:
        n = res["cats"].get(c, 0)
        out.append(f"| {c} | {n} | {n / seen:.1%} |")
    cand = sum(res["cats"].get(c, 0) for c in CANDIDATES)
    out += ["", f"**候補条件(文字あり + 数値だけ)で申告した場合: {cand} 件"
                f"({cand / seen:.1%})**", "",
            "| 候補のうち、空でない行の続く数 | 件数 |", "|---|---:|"]
    for b in ("1行", "2〜3行", "4行以上"):
        out.append(f"| {b} | {res['runs'].get(b, 0)} |")
    if res["errors"]:
        out += ["", "読めなかったもの(例外の種類と件数): "
                + ", ".join(f"{k} {v}" for k, v in sorted(res["errors"].items()))]
    out += ["", "_セルの値・ラベルの文字・シート名・ファイル名・設定の中身・ルール名は"
                "含まれていません。_"]
    return "\n".join(out) + "\n"


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("xlsx", nargs="+")
    ap.add_argument("--toml", required=True)
    ap.add_argument("--profile", default=None,
                    help="プロファイル名(設定にプロファイルが1つなら省略可)")
    ap.add_argument("-o", "--out", default=None, help="出力ファイル(UTF-8)")
    a = ap.parse_args(argv)
    paths, missing = expand_paths(a.xlsx)
    if not report_missing(paths, missing):
        return 2
    try:
        name = a.profile
        if name is None:
            names = core.list_profiles(a.toml)
            if len(names) != 1:
                print("プロファイルが複数あります。--profile で指定してください。",
                      file=sys.stderr)
                return 2
            name = names[0]
        res = count(paths, a.toml, name)
    except Exception as e:
        print(f"設定を読めませんでした({type(e).__name__})", file=sys.stderr)
        return 1
    text = render(res)
    if a.out:
        Path(a.out).write_text(text, encoding="utf-8")
        print(f"{a.out} に書きました。", file=sys.stderr)
    else:
        sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
