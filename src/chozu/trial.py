# -*- coding: utf-8 -*-
"""chozu try — ルール1本を、設定を書き換えずに全シートで試す

ルールを直すときの手順は「TOMLを書き換える → 抽出する → NGを見る」だが、
1本のルールの書き方を探っている間は、これを何度も回すことになる。
try は TOML に触らず、ルール1本だけを与えて

  - 何枚のシートで目印が当たったか / 値が取れたか
  - 目印の候補が複数あったシートはどれか(取り違えの温床)
  - どんな値が取れたか(全部同じなら、隣の固定ラベルを拾っている疑い)
  - 既存のルールを置き換える場合、今と比べて増えたか減ったか

を返す。抽出エンジンそのもの(extract_sheet)で評価するので、ここで
得た結果は、同じルールを TOML に書いたときの結果と一致する。

ルールは TOML に書くのと同じ形で渡す(そのまま設定へ貼れる):

    chozu try 基準書.xlsx SPEC --toml 設定.toml \\
        --rule '{ mark = "外径$", at = [0, 2], name = "od" }' --replace od
"""

from __future__ import annotations

import argparse
import dataclasses
import logging
import tomllib
from collections import Counter
from pathlib import Path
from typing import Any, Optional

from chozu import core, trace_json
from chozu.i18n import tr

logger = logging.getLogger("chozu.trial")

#: 出力形式の版。
SCHEMA_VERSION = 1

#: 既定で載せるシート明細の上限 / 候補の例の上限 / 値の例の上限。
DEFAULT_LIMIT = 50
MAX_CANDIDATES = 5
MAX_VALUES = 10

#: name を省いたときの仮の項目名。
DEFAULT_NAME = "try"


def parse_rule(text: str) -> dict:
    """--rule の文字列(TOMLのインラインテーブル)を辞書にする。"""
    try:
        spec = tomllib.loads("r = " + text.strip())["r"]
    except tomllib.TOMLDecodeError as e:
        raise core.ProfileError(
            tr(("--rule をTOMLとして読めません: {e}\n"
                "  例: --rule '{{ mark = \"外径$\", at = [0, 2] }}'"),
               e=e)) from e
    if not isinstance(spec, dict):
        raise core.ProfileError(
            tr(("--rule はインラインテーブル { mark = ..., at = [...] } "
                "です")))
    return spec


def build_rule(spec: dict) -> core.Rule:
    """辞書から Rule を作る。検証は設定の読み込みと同じ関数に任せる。"""
    spec = dict(spec)
    spec.setdefault("name", DEFAULT_NAME)
    return core._parse_rule_v4(spec, "--rule")


def _bare_profile(rule: core.Rule, normalize: Optional[str]) -> core.Profile:
    """設定なしで試すための、ルール1本だけのプロファイル(シート全体が対象)。"""
    from chozu import text_normalize
    return core.Profile(
        name="", section_names=["0"], header_rows=(["0"], [rule.column_name]),
        header_to_section={}, max_section=0, rules=[[rule]],
        ignore_words=[set()], skip_sheets=frozenset(),
        value_replacements=(),
        text_normalize=normalize or text_normalize.DEFAULT_STRATEGY,
        uses_format_mode=rule.mode in (core.MODE_FORMAT,
                                       core.MODE_FORMAT_ALT))


def _resolve_section(profile: core.Profile, section) -> int:
    """--section(番号 または セクション名)を番号にする。"""
    if section is None:
        return 0
    text = str(section)
    if text in profile.section_names:
        return profile.section_names.index(text)
    try:
        n = int(text)
    except ValueError:
        n = -1
    if not 0 <= n < len(profile.rules):
        raise core.ProfileError(
            tr(("--section {section!r} がありません (番号 "
                "0〜{v} か、名前: {v2})"),
               section=section,
               v=len(profile.rules) - 1,
               v2=', '.join(profile.section_names)))
    return n


def _find_rule(profile: core.Profile, name: str,
               section: Optional[int]) -> "tuple[int, int]":
    """置き換える既存ルールの (セクション番号, セクション内の位置)。"""
    hits = [(s, i) for s, group in enumerate(profile.rules)
            for i, r in enumerate(group)
            if r.name == name and (section is None or s == section)]
    if not hits:
        names = sorted({r.name for g in profile.rules for r in g})
        raise core.ProfileError(
            tr(("--replace {name!r}: その name のルールがありません "
                "(在るのは: {v})"),
               name=name,
               v=', '.join(names)))
    if len(hits) > 1:
        where = ", ".join(tr("セクション{s}の{v}番目", s=s, v=i + 1) for s, i in hits)
        logger.warning(tr(("--replace {0!r}: 同じ name のルールが複数あります({1})"
                           "。最初の1本を置き換えます"), name, where))
    return hits[0]


def make_trial(profile: "Optional[core.Profile]", rule: core.Rule, *,
               section=None, replace: Optional[str] = None,
               normalize: Optional[str] = None,
               ) -> "tuple[core.Profile, Optional[core.Profile], Optional[core.Rule], int]":
    """(試行用プロファイル, 比較元プロファイル, 比較元ルール, セクション番号)。

    設定があるときは、既存のルールを残したままルールを足す(または
    置き換える)。他のルールを残すのは、開放範囲(at の "F")が「他の
    ルールの目印の行」で打ち切られるためで、単独で評価すると結果が変わる。
    """
    if profile is None:
        if replace:
            raise core.ProfileError(
                tr("--replace にはプロファイルの指定が必要です"))
        return _bare_profile(rule, normalize), None, None, 0

    fmt = profile.uses_format_mode or rule.mode in (core.MODE_FORMAT,
                                                    core.MODE_FORMAT_ALT)
    rules = [list(g) for g in profile.rules]
    old_rule = None
    if replace:
        sec_filter = (_resolve_section(profile, section)
                      if section is not None else None)
        sec, pos = _find_rule(profile, replace, sec_filter)
        old_rule = rules[sec][pos]
        rules[sec][pos] = rule
    else:
        sec = _resolve_section(profile, section)
        rules[sec].append(rule)
    trial = dataclasses.replace(profile, rules=rules, uses_format_mode=fmt)
    # 比較元も同じ読み方(表示形式を読むかどうか)に揃える
    base = (dataclasses.replace(profile, uses_format_mode=fmt)
            if old_rule is not None else None)
    return trial, base, old_rule, sec


def _rule_trace(index, sheet, profile, rule) -> core.RuleTrace:
    trace = core.SheetTrace()
    core.extract_sheet(sheet, index, profile,
                       core.ExtractOptions(collect_stats=False), trace=trace)
    for rt in trace.rule_traces:
        if rt.rule is rule:
            return rt
    raise AssertionError(tr("試行ルールのトレースがありません"))   # 到達しない


def _value(rt: core.RuleTrace) -> Optional[str]:
    return rt.cleaned_value if rt.cleaned_value is not None else rt.raw_value


def _status(rt: core.RuleTrace) -> str:
    """ok=値が取れた / no_mark=目印が1つも無い / no_value=目印はあるが値なし。"""
    if _value(rt) is not None:
        return "ok"
    return "no_value" if rt.matches else "no_mark"


class _Tally:
    """ルール1本の、全シートでの成績。"""

    def __init__(self):
        self.sheets = self.hits = self.filled = 0
        self.zero = self.one = self.many = self.max = 0
        self.values: Counter = Counter()

    def add(self, rt: core.RuleTrace) -> None:
        n = len(rt.matches)
        self.sheets += 1
        self.hits += n > 0
        self.zero += n == 0
        self.one += n == 1
        self.many += n > 1
        self.max = max(self.max, n)
        v = _value(rt)
        if v is not None:
            self.filled += 1
            self.values[v] += 1

    def to_dict(self) -> dict:
        return {
            "sheets": self.sheets, "hits": self.hits, "filled": self.filled,
            "candidates": {"zero": self.zero, "one": self.one,
                           "many": self.many, "max": self.max},
            "distinct_values": len(self.values),
            "top_values": [{"value": v, "count": n}
                           for v, n in self.values.most_common(MAX_VALUES)],
        }


def _rule_dict(rule: core.Rule) -> dict:
    return {"name": rule.name, "pattern": rule.pattern,
            "mode": core.MODE_LABELS.get(rule.mode, str(rule.mode)),
            "offsets": list(rule.offsets), "occurrence": rule.occurrence}


def run_trial(excel_path: "str | Path", rule: core.Rule, *,
              profile: "Optional[core.Profile]" = None, section=None,
              replace: Optional[str] = None,
              sheets: "Optional[list[str]]" = None,
              normalize: Optional[str] = None,
              limit: Optional[int] = DEFAULT_LIMIT) -> dict:
    """ルールを全シートで評価し、結果を辞書で返す(ファイルは書かない)。

    limit: シート明細の上限。None で全シート。既定では「値が取れなかった・
        候補が複数・比較元と結果が違う」シートだけを載せる ―― 問題なく
        取れたシートを数千行並べても、読む側の役に立たないため。
    """
    trial, base, old_rule, sec = make_trial(
        profile, rule, section=section, replace=replace, normalize=normalize)
    reader = core.WorkbookReader(excel_path,
                                 need_formats=trial.uses_format_mode,
                                 normalizer=trial.normalizer,
                                 **trial.read_limits)
    if sheets:
        missing = [s for s in sheets if s not in reader.sheet_names]
        if missing:
            raise core.ChozuError(tr("シートがありません: {missing}", missing=missing))
        targets = list(sheets)
    else:
        targets = [s for s in reader.sheet_names
                   if s not in trial.skip_sheets]

    tally, base_tally = _Tally(), _Tally()
    changes = Counter()
    notable: list[dict] = []
    everything: list[dict] = []
    for name in targets:
        index = reader.sheet_index(name)
        rt = _rule_trace(index, name, trial, rule)
        tally.add(rt)
        value = _value(rt)
        rec: dict[str, Any] = {
            "sheet": name, "status": _status(rt),
            "candidate_count": len(rt.matches),
            "candidates": [{"a1": trace_json._a1((r, c)), "text": v}
                           for r, c, v in rt.matches[:MAX_CANDIDATES]],
            "chosen": trace_json._a1(rt.chosen),
            "target_cells": [trace_json._a1(rc) for rc in rt.target_cells],
            "value": value,
        }
        differs = False
        if base is not None:
            brt = _rule_trace(index, name, base, old_rule)
            base_tally.add(brt)
            before = _value(brt)
            rec["before"] = before
            kind = ("same" if before == value else
                    "gained" if before is None else
                    "lost" if value is None else "changed")
            changes[kind] += 1
            differs = kind != "same"
            rec["change"] = kind
        everything.append(rec)
        if rec["status"] != "ok" or rec["candidate_count"] > 1 or differs:
            notable.append(rec)
    core.log_outside(reader.outside.values())

    listed = everything if limit is None else notable[:limit]
    out: dict[str, Any] = {
        "schema": SCHEMA_VERSION,
        "kind": "try_result",
        "source": Path(excel_path).name,
        "profile": profile.name if profile is not None else None,
        "section": (trial.section_names[sec]
                    if sec < len(trial.section_names) else str(sec)),
        "rule": _rule_dict(rule),
        "result": tally.to_dict(),
    }
    if base is not None:
        out["replaces"] = _rule_dict(old_rule)
        out["before"] = base_tally.to_dict()
        # gained=今は取れず試行で取れた / lost=今は取れて試行で取れない /
        # changed=どちらも取れたが値が違う
        out["changes"] = {k: changes.get(k, 0)
                          for k in ("gained", "lost", "changed", "same")}
    out["sheets"] = listed
    out["sheets_listed"] = ("all" if limit is None else "notable")
    out["sheets_truncated"] = limit is not None and len(notable) > limit
    return out


def format_text(d: dict) -> str:
    """人が読む用の要約。"""
    r = d["result"]
    c = r["candidates"]
    lines = [
        tr(("ルール: mark={v!r} at={v2} mode={v3} "
            "occ={v4} (セクション: {v5})"),
           v=d['rule']['pattern'],
           v2=d['rule']['offsets'],
           v3=d['rule']['mode'],
           v4=d['rule']['occurrence'],
           v5=d['section']),
        tr("シート {v}枚: 目印が当たった {v2} / 値が取れた {v3}",
           v=r['sheets'],
           v2=r['hits'],
           v3=r['filled']),
        tr(("候補数: 0個 {v}枚 / 1個 {v2}枚 / 複数 {v3}枚 "
            "(最大 {v4}個)"),
           v=c['zero'],
           v2=c['one'],
           v3=c['many'],
           v4=c['max']),
        tr("値の種類: {v}", v=r['distinct_values']),
    ]
    for tv in r["top_values"][:5]:
        lines.append(tr("  {v:>5}枚  {v2!r}", v=tv['count'], v2=tv['value']))
    if "changes" in d:
        ch, b = d["changes"], d["before"]
        lines.append(
            tr("今のルール({v!r})との比較: 値が取れた {v2} → {v3}",
               v=d['replaces']['pattern'],
               v2=b['filled'],
               v3=r['filled']))
        lines.append(
            tr(("  新たに取れた {v} / 取れなくなった {v2} / "
                "値が変わった {v3} / 同じ {v4}"),
               v=ch['gained'],
               v2=ch['lost'],
               v3=ch['changed'],
               v4=ch['same']))
    if d["sheets"] and d["sheets_listed"] == "notable":
        lines.append(tr("要確認のシート:"))
        for s in d["sheets"][:20]:
            extra = tr(" (今: {v!r})", v=s['before']) if "before" in s else ""
            lines.append(tr("  {v}: {v2} 候補{v3} 値={v4!r}{extra}",
                            v=s['sheet'],
                            v2=s['status'],
                            v3=s['candidate_count'],
                            v4=s['value'],
                            extra=extra))
        rest = len(d["sheets"]) - 20
        if rest > 0 or d["sheets_truncated"]:
            lines.append(tr("  …(全件は --format json)"))
    return "\n".join(lines)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="chozu try",
        description=tr("ルール1本を、設定を書き換えずに全シートで試す"))
    ap.add_argument("excel")
    ap.add_argument("profile", nargs="?", default=None,
                    help=tr("プロファイル名(省略可)。渡すと既存のルール・セクション区切り・正規化方式の下で試す"))
    ap.add_argument("--toml", default=core.DEFAULT_TOML,
                    help=tr("設定TOMLファイル(既定: {DEFAULT_TOML})",
                            DEFAULT_TOML=core.DEFAULT_TOML))
    ap.add_argument("--rule", default=None,
                    help=tr("試すルール。TOMLに書くのと同じインラインテーブル: '{ mark = \"外径$\", at = [0, 2] }'"))
    ap.add_argument("--mark", default=None, help=tr("目印の正規表現(--rule の代わり)"))
    ap.add_argument("--at", default=None,
                    help=tr("オフセット(--rule の代わり)。例: 0,2 / 0,0,F,1"))
    ap.add_argument("--mode", default=None, help="text/date/format/range")
    ap.add_argument("--occ", type=int, default=None, help=tr("何番目の一致か"))
    ap.add_argument("--section", default=None,
                    help=tr("ルールを置くセクション(番号 または 名前。既定: 0)"))
    ap.add_argument("--replace", default=None, metavar="NAME",
                    help=tr("この name の既存ルールと置き換え、今の結果と比べる"))
    ap.add_argument("--sheet", action="append", default=None,
                    help=tr("対象シート(複数回指定可。省略時は全シート)"))
    ap.add_argument("--all-sheets", action="store_true",
                    help=tr("全シートの明細を出す(既定は要確認のシートだけ)"))
    ap.add_argument("--limit", type=int, default=DEFAULT_LIMIT,
                    help=tr("シート明細の上限(既定: {DEFAULT_LIMIT})",
                            DEFAULT_LIMIT=DEFAULT_LIMIT))
    ap.add_argument("--normalize", default=None,
                    help=tr("プロファイルを渡さないときの正規化方式"))
    ap.add_argument("--format", choices=("text", "json"), default="text")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(message)s")

    if args.rule:
        spec = parse_rule(args.rule)
    elif args.mark and args.at:
        at: list = []
        for part in args.at.split(","):
            part = part.strip()
            try:
                at.append(int(part))
            except ValueError:
                at.append(part)          # "F"(端まで)
        spec = {"mark": args.mark, "at": at}
    else:
        raise core.ProfileError(
            tr(("試すルールがありません。--rule '{ mark = ..., at = [...] }' "
                "か、--mark と --at を指定してください")))
    if args.mode is not None:
        spec["mode"] = args.mode
    if args.occ is not None:
        spec["occ"] = args.occ
    rule = build_rule(spec)

    profile = (core.load_profile(args.toml, args.profile)
               if args.profile else None)
    result = run_trial(args.excel, rule, profile=profile,
                       section=args.section, replace=args.replace,
                       sheets=args.sheet, normalize=args.normalize,
                       limit=None if args.all_sheets else args.limit)
    if args.format == "json":
        trace_json.print_json(result, indent=True)
    else:
        print(format_text(result))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
