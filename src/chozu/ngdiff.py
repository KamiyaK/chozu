# -*- coding: utf-8 -*-
"""chozu diff — 2つの NGレポート(_ng.csv)を比べる

設定を直したあとに知りたいのは「直したかった所が直ったか」だけでなく
「他のシートが悪化していないか」である。1本のルールを直すと、別の様式の
シートで目印が当たらなくなる、といったことが普通に起きる。

GUIの差分ビューと同じ core.diff_ngs を使い、結果を機械可読に出す。
抽出はしない ―― 既にある2つの結果を突き合わせるだけ。

比べる2つは **同じ入力** から作ったものであること。入力が違えば、差分は
設定の違いではなくデータの違いを表してしまう(ここでは検知できない)。
設定が同じかどうかは、_ng.csv 先頭の素性行から分かるので併せて出す。
"""

from __future__ import annotations

import argparse
import csv
import re
from collections import Counter
from pathlib import Path
from typing import Any, Optional

from chozu import core, trace_json
from chozu.i18n import tr

#: 出力形式の版。
SCHEMA_VERSION = 1

#: 明細に載せる件数の既定の上限(悪化・改善それぞれ)。
DEFAULT_LIMIT = 200

_DIGEST_RE = re.compile(r"sha256:([0-9a-f]+)")


def read_stamp(path: "str | Path") -> Optional[str]:
    """_ng.csv 先頭の素性行(# chozu: ...)を返す。無ければ None。"""
    with open(path, "r", newline="", encoding="utf-8-sig") as f:
        first = next(csv.reader(f), None)
    if first and str(first[0]).startswith(core._STAMP_PREFIX):
        return str(first[0])[len(core._STAMP_PREFIX):].strip()
    return None


def _digest(stamp: Optional[str]) -> Optional[str]:
    m = _DIGEST_RE.search(stamp or "")
    return m.group(1) if m else None


def _rec(n: "core.NgRecord") -> dict:
    out = {"sheet": n.sheet, "section": n.section, "name": n.name,
           "ng_type": n.ng_type, "pattern": n.pattern}
    if n.source:
        out["source"] = n.source
    return out


def _counts(ngs: "list[core.NgRecord]") -> dict:
    c = Counter(n.ng_type for n in ngs)
    return {
        "required": c["NG1"] + c["NG2"],
        "optional": c["NG11"] + c["NG12"],
        "unused": c["UNUSED"],
    }


def _by_item(ngs: "list[core.NgRecord]") -> Counter:
    """項目名ごとの件数(UNUSED は項目ではないので数えない)。"""
    return Counter(n.name for n in ngs if n.ng_type != "UNUSED" and n.name)


def compare(old_path: "str | Path", new_path: "str | Path", *,
            limit: Optional[int] = DEFAULT_LIMIT) -> dict:
    """old → new の差分を辞書で返す。

    regressions … old に無く new に有る(悪化)
    fixes       … old に有り new に無い(改善)
    同じ項目の NG1 が NG2 に変わった場合は、NG1 の改善と NG2 の悪化として
    1件ずつ現れる(種別がキーに入っているため)。by_item の net で、項目
    単位の増減が分かる。
    """
    old = core.load_ng_csv(old_path, strict=True)
    new = core.load_ng_csv(new_path, strict=True)
    diff = core.diff_ngs(old, new)
    old_stamp, new_stamp = read_stamp(old_path), read_stamp(new_path)
    od, nd = _digest(old_stamp), _digest(new_stamp)

    reg_items, fix_items = _by_item(diff.regressions), _by_item(diff.fixes)
    by_item = [
        {"name": name, "regressions": reg_items[name],
         "fixes": fix_items[name], "net": reg_items[name] - fix_items[name]}
        for name in sorted(set(reg_items) | set(fix_items),
                           key=lambda n: (fix_items[n] - reg_items[n], n))]

    def _listed(recs):
        return [_rec(n) for n in (recs if limit is None else recs[:limit])]

    out: dict[str, Any] = {
        "schema": SCHEMA_VERSION,
        "kind": "ng_diff",
        "old": {"path": str(old_path), "config": old_stamp,
                "total": _counts(old)},
        "new": {"path": str(new_path), "config": new_stamp,
                "total": _counts(new)},
        # 素性行が両方にあるときだけ判定する(片方でも無ければ null)
        "same_config": (od == nd) if od and nd else None,
        # 元ファイルの比べ方で知らせること(core.NgDiff.source_note)
        "source_note": diff.source_note,
        "regressions": _counts(diff.regressions),
        "fixes": _counts(diff.fixes),
        "common": diff.common_count,
        "by_item": by_item,
        "regression_records": _listed(diff.regressions),
        "fix_records": _listed(diff.fixes),
        "truncated": limit is not None and (
            len(diff.regressions) > limit or len(diff.fixes) > limit),
    }
    return out


def format_text(d: dict) -> str:
    r, f = d["regressions"], d["fixes"]
    o, n = d["old"]["total"], d["new"]["total"]
    lines = [
        tr(("必須NG: {v} → {v2}   任意NG: {v3} "
            "→ {v4}   余りセル: {v5} → {v6}"),
           v=o['required'],
           v2=n['required'],
           v3=o['optional'],
           v4=n['optional'],
           v5=o['unused'],
           v6=n['unused']),
        tr("悪化: 必須 {v} / 任意 {v2} / 余りセル {v3}",
           v=r['required'],
           v2=r['optional'],
           v3=r['unused']),
        tr("改善: 必須 {v} / 任意 {v2} / 余りセル {v3}",
           v=f['required'],
           v2=f['optional'],
           v3=f['unused']),
        tr("変わらず: {v}", v=d['common']),
    ]
    if d["same_config"]:
        lines.append(tr("注意: 2つは同じ設定で出した結果です(差分は入力の違いによるものです)"))
    if d["source_note"] == "missing_column":
        lines.append(tr("注意: 片方に「元ファイル」列が無いので、違うファイルにある同じ名前のシートは区別していません"))
    elif d["source_note"] == "no_common_file":
        lines.append(tr("注意: NGのあるファイル名に共通するものがありません。別の帳票として比べています"))
    if d["by_item"]:
        lines.append(tr("項目ごと(悪化 / 改善):"))
        for it in d["by_item"]:
            lines.append(f"  {it['name']}: +{it['regressions']} / "
                         f"-{it['fixes']}")
    shown = [x for x in d["regression_records"] if x["ng_type"] != "UNUSED"]
    if shown:
        lines.append(tr("悪化した項目:"))
        for x in shown[:30]:
            src = f"{x['source']} / " if x.get("source") else ""
            lines.append(f"  {src}{x['sheet']}: {x['name']} {x['ng_type']} "
                         f"({x['pattern']})")
        if len(shown) > 30 or d["truncated"]:
            lines.append(tr("  …(全件は --format json)"))
    return "\n".join(lines)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="chozu diff",
        description=tr(("2つのNGレポート(_ng.csv)を比べ、改善と悪化を出す。"
                        "2つは同じ入力から作ったものであること")))
    ap.add_argument("old", help=tr("直す前の _ng.csv"))
    ap.add_argument("new", help=tr("直した後の _ng.csv"))
    ap.add_argument("--format", choices=("text", "json"), default="text")
    ap.add_argument("--limit", type=int, default=DEFAULT_LIMIT,
                    help=tr("明細の上限(悪化・改善それぞれ。既定: {DEFAULT_LIMIT})",
                            DEFAULT_LIMIT=DEFAULT_LIMIT))
    ap.add_argument("--all", action="store_true", help=tr("明細を全件出す"))
    ap.add_argument("--fail-on", choices=("regression", "any"), default=None,
                    help=tr(("regression: 必須NGの悪化があれば終了コード{EXIT_NG}。"
                             "any: 任意NGの悪化も含める"),
                            EXIT_NG=core.EXIT_NG))
    args = ap.parse_args(argv)

    for p in (args.old, args.new):
        if not Path(p).is_file():
            raise core.ChozuError(tr("ファイルがありません: {p}", p=p))
    d = compare(args.old, args.new, limit=None if args.all else args.limit)
    if args.format == "json":
        trace_json.print_json(d, indent=True)
    else:
        print(format_text(d))
    r = d["regressions"]
    if args.fail_on and (r["required"]
                         or (args.fail_on == "any" and r["optional"])):
        return core.EXIT_NG
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
