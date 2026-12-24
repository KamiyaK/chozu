# -*- coding: utf-8 -*-
"""chozu の本体CSVを2つ比べて、違うセルを数える(版を上げる前後の確認用)。

chozu の版を上げたときに、同じ帳票・同じ設定で出した前後の CSV を比べる。
**読むだけ**で、何も書き換えない。Python だけで動く(chozu が無くてもよい)。

**出すのは件数だけ。** セルの値、シート名、項目名、ファイル名は出さないので、
そのまま貼ってよい。中身は --show を付けたときだけ画面に出る(貼らないこと)。

使い方:
    python tools/compare_csv.py 前.csv 新しい.csv
    python tools/compare_csv.py 前.csv 新しい.csv --show

前と新しいほうを逆に渡しても、件数の合計は変わらない(増えた・消えたが入れ
替わるだけ)。更新日時が逆のときは知らせる。

設定を直した効果を見るときは、NG を比べる `chozu diff` のほうが向いている。
終了コード: 0 = 同じ / 1 = 違いがある / 2 = 比べられない
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from collections import Counter

SHEET_HEADS = ("シート名", "Sheet name", "Sheet")
SOURCE_HEADS = ("元ファイル", "Source file")
KINDS = ("値が入った(前は空かNG)", "値が消えた(今は空かNG)", "桁区切りの違い",
         "別の値になった")
_EMPTY = {"", "NG1", "NG2"}


class CompareError(Exception):
    pass


def numbered(items):
    """同じ名前が2回目以降に出たら番号を付けて区別する。"""
    seen: Counter = Counter()
    out = []
    for x in items:
        seen[x] += 1
        out.append((x, seen[x]))
    return out


def load(path, which):
    """(項目の列, {シート: {列: 値}})。エラーにファイル名は入れない。"""
    csv.field_size_limit(10_000_000)
    try:
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = [r for r in csv.reader(f) if r]
    except OSError as e:
        raise CompareError(f"{which}のファイルを開けません({type(e).__name__})")
    except (UnicodeDecodeError, csv.Error):
        raise CompareError(f"{which}のファイルを CSV(UTF-8)として読めません")
    while rows and rows[0][0].startswith("# chozu:"):
        rows = rows[1:]
    head = rows[0] if rows else [""]
    if len(head) > 3 and rows[1:] and all(
            len(r) > 3 and re.fullmatch(r"NG\d+|UNUSED", r[3])
            for r in rows[1:]):
        raise CompareError(f"{which}のファイルは NG レポートです。"
                           "_ng の付かない本体の CSV を指定してください")
    if head[0] in SOURCE_HEADS:
        keys = 2
    elif head[0] in SHEET_HEADS:
        keys = 1
    else:
        raise CompareError(f"{which}のファイルは chozu の本体の CSV ではないようです"
                           "(1列目の見出しが違います)")
    cols = numbered(head)
    names = numbered(tuple(r[:keys]) for r in rows[1:])
    return cols[keys:], {n: dict(zip(cols, r))
                         for n, r in zip(names, rows[1:])}


def _joined(value):
    """0.25.3 以前の「重複の集約」。1,000,000 を 1,000 にしていた。"""
    parts = [p for p in re.split(r"\s*[,、，]\s*", value.strip()) if p]
    uniq = list(dict.fromkeys(parts))
    return ",".join(uniq) if len(uniq) < len(parts) else value.strip()


def kind_of(a, b):
    if a in _EMPTY:
        return KINDS[0] if b not in _EMPTY else KINDS[3]
    if b in _EMPTY:
        return KINDS[1]
    # どちら向きに渡しても見つける
    if _joined(b) == a.strip() or _joined(a) == b.strip():
        return KINDS[2]
    return KINDS[3]


def compare(old_path, new_path):
    (h1, old), (h2, new) = load(old_path, "前"), load(new_path, "新しいほう")
    known = set(h2)
    # missing_info は NG と余りセルの一覧で、項目の値ではない
    cols = [c for c in h1 if c in known and not c[0].startswith("missing_info")]
    both = [k for k in old if k in new]
    diffs = [(kind_of(a, b), k, c, a, b)
             for k in both for c in cols
             for a, b in [(old[k].get(c, ""), new[k].get(c, ""))] if a != b]
    return {"sheets": len(both), "cols": len(cols),
            "only_old": len(old) - len(both), "only_new": len(new) - len(both),
            "only_cols": len(set(h1) ^ known), "diffs": diffs}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description="chozu の本体CSVを2つ比べて、違うセルを数える")
    ap.add_argument("old", help="前の CSV")
    ap.add_argument("new", help="新しい CSV")
    ap.add_argument("--show", action="store_true",
                    help="違うセルの中身も出す(値や名前が出るので、貼らないこと)")
    args = ap.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")    # 出せない文字で止まらない
    try:
        r = compare(args.old, args.new)
        if os.path.samefile(args.old, args.new):
            raise CompareError("同じファイルを2回指定しています")
    except CompareError as e:
        print(f"比べられません: {e}", file=sys.stderr)
        return 2
    if os.path.getmtime(args.old) > os.path.getmtime(args.new):
        print("注意: 「前」に渡したファイルのほうが新しい日時です。"
              "逆でないか確かめてください")
    diffs = r["diffs"]
    print(f"比べたシート: {r['sheets']} / 比べた列: {r['cols']}")
    print(f"片方にしかないシート: 前だけ {r['only_old']}, "
          f"新しいほうだけ {r['only_new']}")
    print(f"片方にしかない列: {r['only_cols']}")
    print(f"違うセル: {len(diffs)}")
    for kind in KINDS:
        hit = [d for d in diffs if d[0] == kind]
        if hit:
            print(f"  {kind}: {len(hit)}(列 {len({d[2] for d in hit})}, "
                  f"シート {len({d[1] for d in hit})})")
    if not r["sheets"] or not r["cols"]:
        print("注意: 共通するシートか列がありません。同じ帳票の CSV か確かめてください")
    elif not diffs and not (r["only_old"] or r["only_new"] or r["only_cols"]):
        print("→ 同じです")
    if args.show:
        for kind, key, col, a, b in diffs:
            print(f"{kind} | {' / '.join(key[0])} | {col[0]} | {a!r} → {b!r}")
    same = r["sheets"] and r["cols"] and not (
        diffs or r["only_old"] or r["only_new"] or r["only_cols"])
    return 0 if same else 1


if __name__ == "__main__":
    raise SystemExit(main())
