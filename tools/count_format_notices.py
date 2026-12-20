# -*- coding: utf-8 -*-
"""実帳票で、mode="format" の書式の申告が何件出るかを数える(調査用)。

設定には関係なく、ブック内の **数値セルすべて** に mode="format" を当てた
とみなして数える。実際の抽出では、mode="format" のルールが拾ったセル
だけが申告されるので、これより少なくなる。

使い方:
    python tools/count_format_notices.py 帳票.xlsx [帳票2.xlsx ...] [--examples 3]

出力: 申告の種別ごとのセル数と、書式ごとの内訳(多い順)。各書式に
値の例(元の値 → 出す値)を添える。
"""

import argparse
import glob
import sys
from collections import Counter, defaultdict
from pathlib import Path

from chozu import core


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


def count(paths, n_examples=3):
    by_kind: Counter = Counter()
    by_fmt: Counter = Counter()
    examples = defaultdict(list)
    for path in paths:
        reader = core.WorkbookReader(path, need_formats=True)
        for sheet in reader.sheet_names:
            try:
                index = reader.sheet_index(sheet)
            except core.SheetError as e:
                print(f"skip {Path(path).name}/{sheet}: {e}", file=sys.stderr)
                continue
            for rc, fmt in index.fmt.items():
                raw = index.raw.get(rc)
                if core.is_date_format(fmt):
                    continue            # 日付は format-date(別の申告)
                out, kind = core.format_number_ex(raw, fmt)
                if kind is None:
                    continue
                by_kind[kind] += 1
                by_fmt[(kind, fmt)] += 1
                ex = examples[(kind, fmt)]
                if len(ex) < n_examples:
                    ex.append((core.to_text(raw), out))
    return by_kind, by_fmt, examples


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("xlsx", nargs="+")
    ap.add_argument("--examples", type=int, default=3)
    a = ap.parse_args(argv)
    paths, missing = expand_paths(a.xlsx)
    if not report_missing(paths, missing):
        return 2
    by_kind, by_fmt, examples = count(paths, a.examples)
    print("種別ごとのセル数:")
    for kind in ("format-not-applied", "format-partial"):
        print(f"  {kind:20} {by_kind.get(kind, 0):>8,}")
    print()
    print(f"{'種別':20} {'セル数':>8}  書式 / 例(元の値 → 出す値)")
    for (kind, fmt), n in by_fmt.most_common():
        ex = ", ".join(f"{r!r} → {o!r}" for r, o in examples[(kind, fmt)])
        print(f"{kind:20} {n:>8,}  {fmt}")
        print(f"{'':20} {'':>8}    {ex}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
