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
import re
import sys
from collections import Counter
from pathlib import Path

from chozu import core

TOTAL_RE = re.compile(r"^\s*(合計|小計|総計|計|total|subtotal|sum)\b", re.IGNORECASE)
NUM_RE = re.compile(r"^[\s+\-]?[\d,]*\.?\d+(e[+\-]?\d+)?\s*$", re.IGNORECASE)
CATS = ("空行", "目印・見出し", "合計らしい", "文字あり", "数値だけ")
CANDIDATES = ("文字あり", "数値だけ")
MAX_RUN = 50


def _cells(index, r, c0, c1):
    return [v for c, v in index.rows.get(r, ()) if c0 <= c <= c1]


def _classify(index, r, c0, c1, mark_rows):
    cells = _cells(index, r, c0, c1)
    if not cells:
        return "空行"
    if r in mark_rows:
        return "目印・見出し"
    if any(TOTAL_RE.match(v) for v in cells):
        return "合計らしい"
    if all(NUM_RE.match(v) for v in cells):
        return "数値だけ"
    return "文字あり"


def _run_length(index, r, c0, c1, mark_rows):
    """r から続く「空でなく、目印・見出しでもない」行の数。"""
    n = 0
    while n < MAX_RUN and _cells(index, r + n, c0, c1) and (r + n) not in mark_rows:
        n += 1
    return n


def _bucket(n):
    return "1行" if n <= 1 else "2〜3行" if n <= 3 else "4行以上"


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
                cat = _classify(index, nxt, c0, c1, mark_rows)
                cats[cat] += 1
                if cat in CANDIDATES:
                    runs[_bucket(_run_length(index, nxt, c0, c1, mark_rows))] += 1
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
    paths = []
    for p in a.xlsx:
        paths += sorted(glob.glob(p)) if any(ch in p for ch in "*?[") else [p]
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
