# -*- coding: utf-8 -*-
"""chozu dump — シートを「chozu が見ているとおり」に書き出す

設定(TOML)を書く側が知りたいのは Excel の生の中身ではなく、**chozu が
目印の照合や値の取り出しに使う文字列** である。自前で Excel を読むと、

  - 目印の照合は正規化後の文字列に対して行われる(全角英数→半角など)
  - 整数は 450.0 ではなく "450" になる
  - mode="format" は表示形式を再現した文字列を出す(35 → "35mm")
  - 日付は mode="date" で "2026-07-01" になる

といった差を全部自分で再現しなければならず、ずれた前提でルールを書く
ことになる。dump はその差を埋める: 1セルにつき「目印として何に見えるか」
「各モードで何が取れるか」を、座標つきで並べる。

出力は JSONL(1行1シート)。抽出はしない ―― 設定が無くても使える。
設定を渡したときは、その設定の正規化方式とセクション区切りも反映する。
"""

from __future__ import annotations

import argparse
import logging
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterator, Optional

from chozu import core, text_normalize, trace_json
from chozu.i18n import tr

logger = logging.getLogger("chozu.dump")

#: 出力形式の版。
SCHEMA_VERSION = 1


def _parse_rows(spec: Optional[str]) -> "Optional[tuple[int, int]]":
    """"10-40" / "10-" / "-40" / "12" を (開始行, 終了行) にする。"""
    if not spec:
        return None
    text = spec.strip()
    try:
        if "-" in text:
            a, b = text.split("-", 1)
            lo = int(a) if a.strip() else 1
            hi = int(b) if b.strip() else sys.maxsize
        else:
            lo = hi = int(text)
    except ValueError:
        raise core.ChozuError(
            tr(("--rows の指定が読めません: {spec!r} (例:"
                " 10-40 / 10- / -40)"),
               spec=spec))
    if lo < 1 or hi < lo:
        raise core.ChozuError(tr("--rows の範囲が不正です: {spec!r}", spec=spec))
    return lo, hi


def cell_to_dict(index: core.SheetIndex, r: int, c: int, text: str) -> dict:
    """1セルを辞書にする。値が同じになるキーは省く(出力を小さく保つ)。

    text   … 正規化後の文字列。目印(mark)の正規表現はこれに当てる。
    value  … mode="text" で取れる値。text と違うときだけ出す
             (正規化は照合用で、取り出す値は元の表記のまま)。
    type   … number / date / bool。文字列のセルには付けない。
    fmt    … セルの表示形式(設定に mode="format" のルールがあるか、
             --formats を付けたときだけ読む)。
    format … mode="format" で取れる値。value と違うときだけ出す。
    date   … mode="date" で取れる値。日付セルにだけ出す。
    """
    raw = index.raw[(r, c)]
    out: dict[str, Any] = {"a1": trace_json._a1((r, c)), "row": r, "col": c,
                           "text": text}
    value = core.to_text(raw)
    if value != text:
        out["value"] = value
    if isinstance(raw, bool):
        out["type"] = "bool"
    elif isinstance(raw, (int, float)):
        out["type"] = "number"
        fmt = index.fmt.get((r, c))
        if fmt:
            out["fmt"] = fmt
            if core.is_date_format(fmt):
                out["date"] = core._cell_as_date_str(raw)
            else:
                shown = core.format_number(raw, fmt)
                if shown != value:
                    out["format"] = shown
    elif isinstance(raw, (datetime, date)):
        out["type"] = "date"
        out["date"] = core._cell_as_date_str(raw)
        fmt = index.fmt.get((r, c))
        if fmt:
            out["fmt"] = fmt
    return out


def sheet_to_dict(sheet: str, index: core.SheetIndex,
                  profile: "Optional[core.Profile]" = None,
                  rows: "Optional[tuple[int, int]]" = None,
                  source: Optional[str] = None) -> dict:
    """1シート分(JSONL の1行)。"""
    lo, hi = rows or (1, index.last_row)
    hi = min(hi, index.last_row)
    out: dict[str, Any] = {
        "schema": SCHEMA_VERSION,
        "kind": "sheet_dump",
        "sheet": sheet,
        "last_row": index.last_row,
        "last_col": index.last_col,
    }
    if source:
        out["source"] = source
    if rows:
        out["rows"] = {"from": lo, "to": hi}
    if profile is not None:
        out["profile"] = profile.name
        ranges, rescued = core._section_layout(index, profile)
        out["sections"] = [
            {"index": i, "name": (profile.section_names[i]
                                  if i < len(profile.section_names)
                                  else str(i)),
             "start_row": r0, "end_row": r1,
             "detected": r0 <= r1 and i not in rescued,
             "rescued": i in rescued}
            for i, (r0, r1) in enumerate(ranges)]
    out["cells"] = [cell_to_dict(index, r, c, v)
                    for r, c, v in index.iter_range(lo, hi)]
    return out


def iter_dump(excel_path: "str | Path", *,
              profile: "Optional[core.Profile]" = None,
              sheets: "Optional[list[str]]" = None,
              rows: "Optional[tuple[int, int]]" = None,
              normalize: Optional[str] = None,
              formats: bool = False) -> Iterator[dict]:
    """シートごとの辞書を順に返す(大きなブックでも1枚ずつ流せる)。

    profile を渡すと正規化方式・セクション区切り・skip_sheets を反映する。
    シートを名前で指定したときは skip_sheets に入っていても出す
    (「なぜ読まれないのか」を調べたい場面があるため)。
    """
    if profile is not None:
        norm = profile.normalizer
        need_formats = formats or profile.uses_format_mode
    else:
        norm = text_normalize.get(normalize or text_normalize.DEFAULT_STRATEGY)
        need_formats = formats
    reader = core.WorkbookReader(excel_path, need_formats=need_formats,
                                 normalizer=norm,
                                 **(profile.read_limits if profile is not None else {}))
    if sheets:
        missing = [s for s in sheets if s not in reader.sheet_names]
        if missing:
            raise core.ChozuError(
                tr("シートがありません: {missing} (在るのは: {sheet_names})",
                   missing=missing,
                   sheet_names=reader.sheet_names))
        targets = list(sheets)
    else:
        skip = profile.skip_sheets if profile is not None else frozenset()
        targets = [s for s in reader.sheet_names if s not in skip]
    src = Path(excel_path).name
    for name in targets:
        yield sheet_to_dict(name, reader.sheet_index(name), profile,
                            rows=rows, source=src)
    core.log_outside(reader.outside.values())


def list_sheets(excel_path: "str | Path",
                profile: "Optional[core.Profile]" = None) -> dict:
    """ブックのシート名一覧(中身は読まないので速い)。"""
    reader = core.WorkbookReader(excel_path, need_formats=False)
    skip = profile.skip_sheets if profile is not None else frozenset()
    return {
        "schema": SCHEMA_VERSION,
        "kind": "sheet_list",
        "source": Path(excel_path).name,
        "sheets": [{"name": s, "skipped": s in skip}
                   for s in reader.sheet_names],
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="chozu dump",
        description=tr(("シートを chozu が見ているとおり(正規化後の文字列・座標・表示形式つき)"
                        "にJSONLで書き出す。抽出はしない")))
    ap.add_argument("excel")
    ap.add_argument("profile", nargs="?", default=None,
                    help=tr(("プロファイル名(省略可)。渡すとその設定の正規化方式・セクション区切り・skip_sheets "
                             "を反映する")))
    ap.add_argument("--toml", default=core.DEFAULT_TOML,
                    help=tr("設定TOMLファイル(既定: {DEFAULT_TOML})",
                            DEFAULT_TOML=core.DEFAULT_TOML))
    ap.add_argument("--sheet", action="append", default=None,
                    help=tr("対象シート(複数回指定可。省略時は全シート)"))
    ap.add_argument("--rows", default=None,
                    help=tr("行の範囲(例: 1-40 / 10- / -40)"))
    ap.add_argument("--list", action="store_true",
                    help=tr("シート名の一覧だけを出す"))
    ap.add_argument("--formats", action="store_true",
                    help=tr(("セルの表示形式も読む(mode=\"format\" で取れる値を見たいとき。"
                             "設定に format のルールがあれば自動)")))
    ap.add_argument("--normalize", default=None,
                    choices=text_normalize.available(),
                    help=tr("プロファイルを渡さないときの正規化方式(既定: {DEFAULT_STRATEGY})",
                            DEFAULT_STRATEGY=text_normalize.DEFAULT_STRATEGY))
    ap.add_argument("-o", "--out", default=None,
                    help=tr("出力ファイル(省略時は標準出力)"))
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(message)s")

    profile = (core.load_profile(args.toml, args.profile)
               if args.profile else None)
    if args.list:
        trace_json.print_json(list_sheets(args.excel, profile), indent=True)
        return 0

    recs = iter_dump(args.excel, profile=profile, sheets=args.sheet,
                     rows=_parse_rows(args.rows), normalize=args.normalize,
                     formats=args.formats)
    if args.out:
        out = core.guard_output(args.out, args.excel,
                                args.toml if args.profile else None)
        out.parent.mkdir(parents=True, exist_ok=True)
        n = 0
        # 先に1枚目を読んでから出力を開く。ブックが読めないときに、空の
        # 出力ファイルだけが残らないようにする。
        recs = iter(recs)
        first = next(recs, None)
        with open(out, "w", encoding="utf-8") as f:
            if first is not None:
                f.write(trace_json.dumps(first) + "\n")
                n += 1
            for rec in recs:
                f.write(trace_json.dumps(rec) + "\n")
                n += 1
        logger.info(tr("ダンプ出力: {0} ({1}シート)", out, n))
    else:
        for rec in recs:
            trace_json.print_json(rec)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
