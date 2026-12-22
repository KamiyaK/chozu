# -*- coding: utf-8 -*-
"""chozu report — Issue に貼るための報告をまとめる。

**セルの値・シート名・ファイル名・設定の中身・項目名は出さない。**
社内の帳票でも安心して実行してもらえることが、このコマンドの約束。
項目名(ルールの name)は、帳票の種類や業種が分かってしまうことがある
ので、`--rules` を付けたときだけ出す。値の例を出すオプションは作らない
(値が要るときは、値を差し替えたサンプルを添付してもらう)。

出すもの:
  - chozu・Python・python-calamine の版、OS
  - 帳票の形: 形式、シート数、1904年日付システムかどうか
  - 設定: check のエラー・警告の件数と、指摘コードごとの件数
  - 抽出: シート数、NG・UNUSED の種類ごとの件数、値の申告の種類ごとの件数、
          一度も当たらないルール・候補が複数あるルールの数
"""

from __future__ import annotations

import argparse
import platform
import sys
from collections import Counter
from pathlib import Path
from typing import Optional

import chozu
from chozu import core, trace_json
from chozu.i18n import tr

SCHEMA_VERSION = 1


def _package_version(name: str) -> str:
    try:
        from importlib.metadata import version
        return version(name)
    except Exception:
        return "?"


def environment() -> dict:
    return {
        "chozu": chozu.__version__,
        "python": platform.python_version(),
        "python_calamine": _package_version("python-calamine"),
        "os": f"{platform.system()} {platform.release()}".strip(),
    }


def workbook_shape(path: Path) -> dict:
    """形式・シート数・1904年日付システムかどうか(名前は出さない)。"""
    out: dict = {"format": path.suffix.lower().lstrip(".") or "?"}
    # 打ち間違いはよくあるので、開けない理由のうち「無い」だけは分けて出す
    # (パスは出さない)
    if not path.exists():
        out["error"] = "not-found"
        return out
    if path.is_dir():
        out["error"] = "is-a-directory"
        return out
    try:
        reader = core.WorkbookReader(path, need_formats=False)
        out["sheets"] = len(reader.sheet_names)
    except Exception as e:      # 開けないこと自体が報告の中身になる
        out["error"] = type(e).__name__
        return out
    out["date1904"] = core.workbook_date1904(path)
    return out


def config_shape(toml: Path) -> dict:
    """check の件数と指摘コード(文言は出さない。文言には名前が入るため)。"""
    if not toml.exists():
        return {"error": "not-found"}
    from chozu.check import check_report
    try:
        rec = check_report(toml)
    except Exception as e:      # 読めないこと自体が報告の中身
        return {"error": type(e).__name__}
    codes = Counter(m.get("code") or "(no code)" for m in rec["messages"])
    out = {"errors": rec["errors"], "warnings": rec["warnings"],
           "codes": dict(sorted(codes.items()))}
    try:
        out["profiles"] = len(core.list_profiles(toml))
    except Exception:
        pass
    return out


def extraction_shape(xlsx: Path, profile: str, toml: Path,
                     with_rules: bool) -> dict:
    from chozu import summary
    try:
        n = len(core.WorkbookReader(xlsx, need_formats=False).sheet_names)
    except Exception:
        n = 0
    # 進み具合は標準エラーへ(標準出力は貼るための本文なので汚さない)。
    # シート名は出さない。
    print(tr("{n} シートを読んでいます。シート数が多いと時間がかかります。", n=n),
          file=sys.stderr, flush=True)
    res = core.extract_workbook(xlsx, profile, toml_path=toml)
    ng = summary.ng_dict(res.ngs)
    cov = res.coverage
    notices: Counter = Counter()
    by_rule: dict = {}
    for kind, rule, count in (cov.notices if cov else ()):
        notices[kind] += count
        if with_rules:
            by_rule.setdefault(rule, {}).setdefault("notices", {})[kind] = count
    out = {
        "sheets_done": res.sheets_done,
        "ng": ng["by_type"],
        "notices": {k: notices[k] for k in core.NOTICE_KINDS if k in notices},
    }
    stats = summary.stats_dict(res.stats)
    if stats is not None:
        att = stats["attention"]
        out["rules_never_matched"] = len(att["dead"])
        out["rules_ambiguous"] = len(att["ambiguous"])
        if with_rules:
            out["rules_never_matched_names"] = att["dead"]
            out["rules_ambiguous_names"] = att["ambiguous"]
    if with_rules:
        for item in ng["by_item"]:
            by_rule.setdefault(item["name"], {})["ng"] = item["count"]
        out["by_rule"] = by_rule
    return out


def build_report(xlsx: Optional[Path], profile: Optional[str],
                 toml: Optional[Path], with_rules: bool = False) -> dict:
    rep: dict = {"schema": SCHEMA_VERSION, "kind": "report",
                 "environment": environment()}
    if xlsx is not None:
        rep["workbook"] = workbook_shape(xlsx)
    if toml is not None:
        rep["config"] = config_shape(toml)
    if xlsx is not None and toml is not None:
        # どんな失敗でも、トレースバック(ファイルのパスが入る)を画面に出さず、
        # 例外の種類だけを報告に収める。失敗したこと自体が報告の中身になる。
        try:
            if "error" in rep["config"] or rep["config"].get("errors"):
                rep["extraction"] = {"skipped": "config-errors"}
                return rep
            if profile is None:
                names = core.list_profiles(toml)
                if len(names) == 1:
                    profile = names[0]
            if profile is None:
                rep["extraction"] = {"skipped": "profile"}
            else:
                rep["extraction"] = extraction_shape(xlsx, profile, toml, with_rules)
        except Exception as e:
            rep["extraction"] = {"error": type(e).__name__}
    return rep


def _table(rows: list) -> list:
    out = ["| | |", "|---|---|"]
    out += [f"| {k} | {v} |" for k, v in rows]
    return out


def _counts(d: dict) -> str:
    return ", ".join(f"{k} {v}" for k, v in d.items() if v) or "0"


def render_markdown(rep: dict) -> str:
    env = rep["environment"]
    lines = ["### chozu report", ""]
    lines += _table([("chozu", env["chozu"]), ("Python", env["python"]),
                     ("python-calamine", env["python_calamine"]),
                     ("OS", env["os"])])
    wb = rep.get("workbook")
    if wb:
        lines += ["", "**Workbook**", ""]
        rows = [("format", wb["format"])]
        if "error" in wb:
            rows.append(("open error", wb["error"]))
        else:
            rows += [("sheets", wb["sheets"]), ("1904 date system", wb["date1904"])]
        lines += _table(rows)
    cfg = rep.get("config")
    if cfg and "error" in cfg:
        lines += ["", "**Config (`chozu check`)**", ""]
        lines += _table([("error", cfg["error"])])
    elif cfg:
        lines += ["", "**Config (`chozu check`)**", ""]
        rows = [("errors", cfg["errors"]), ("warnings", cfg["warnings"]),
                ("codes", _counts(cfg["codes"]))]
        if "profiles" in cfg:
            rows.insert(0, ("profiles", cfg["profiles"]))
        lines += _table(rows)
    ex = rep.get("extraction")
    if ex:
        lines += ["", "**Extraction**", ""]
        if "skipped" in ex:
            lines += _table([("skipped", ex["skipped"])])
        elif "error" in ex:
            lines += _table([("error", ex["error"])])
        else:
            rows = [("sheets", ex["sheets_done"]), ("NG / UNUSED", _counts(ex["ng"])),
                    ("value notices", _counts(ex["notices"]))]
            if "rules_never_matched" in ex:
                rows += [("rules never matched", ex["rules_never_matched"]),
                         ("rules with several candidates", ex["rules_ambiguous"])]
            lines += _table(rows)
            if "by_rule" in ex:
                lines += ["", "| rule | NG | notices |", "|---|---|---|"]
                for name, d in sorted(ex["by_rule"].items()):
                    lines.append(f"| {name} | {d.get('ng', 0)} | "
                                 f"{_counts(d.get('notices', {}))} |")
    # 何が含まれていないかは、貼る人が自分の言語で読めるよう日英併記(訳さない)
    if ex and "by_rule" in ex:
        lines += ["", "_この報告には、セルの値・シート名・ファイル名・設定の中身は含まれて"
                      "いません。項目名(ルールの name)は含まれています(--rules)。_",
                  "_This report contains no cell values, sheet names, file names or "
                  "config content. Field names (rule names) are included (--rules)._"]
    else:
        lines += ["", "_この報告には、セルの値・シート名・ファイル名・設定の中身・項目名は"
                      "含まれていません。_",
                  "_This report contains no cell values, sheet names, file names, "
                  "config content or field names._"]
    return "\n".join(lines) + "\n"


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="chozu report",
        description=tr("Issue に貼るための報告を出す(値・名前・設定の中身は出さない)"))
    ap.add_argument("xlsx", nargs="?", help=tr("帳票(省略すると環境だけ)"))
    ap.add_argument("profile", nargs="?",
                    help=tr("プロファイル名(設定にプロファイルが1つなら省略可)"))
    ap.add_argument("--toml", default=None, help=tr("設定TOMLファイル"))
    ap.add_argument("--rules", action="store_true",
                    help=tr("項目名(ルールの name)ごとの内訳も出す。帳票の種類が分かる"
                            "ことがあるので、貼る前に確認してください"))
    ap.add_argument("--format", choices=("markdown", "json"), default="markdown",
                    help=tr("出力形式(既定: markdown。そのまま Issue に貼れる)"))
    ap.add_argument("-o", "--out", default=None,
                    help=tr("出力ファイル(UTF-8)。この中身を Issue に貼る"))
    args = ap.parse_args(argv)
    xlsx = Path(args.xlsx) if args.xlsx else None
    toml = Path(args.toml) if args.toml else None
    if args.out:
        # 読む前に確かめる。取り違えると、帳票や設定が報告文で上書きされる
        core.guard_output(args.out, xlsx, toml)
    for label, p in ((tr("帳票"), xlsx), (tr("設定"), toml)):
        if p is not None and not p.exists():
            print(tr("{what}のファイルが見つかりません。パスを確かめてください。", what=label),
                  file=sys.stderr)
    if xlsx is None or toml is None:
        print(tr("帳票と設定を付けると、NG や値の申告の件数まで出ます: "
                 "chozu report 帳票.xlsx --toml 設定.toml -o report.md"), file=sys.stderr)
    rep = build_report(xlsx, args.profile, toml, with_rules=args.rules)
    if args.format == "json":
        text = trace_json.dumps(rep, indent=True) + "\n"
    else:
        text = render_markdown(rep)
    if args.out:
        # リダイレクト(>)は環境によって文字コードが変わる(Windows PowerShell は
        # UTF-16)ので、ファイルに出すときはこちらで UTF-8 を指定して書く
        Path(args.out).write_text(text, encoding="utf-8")
        print(tr("{path} に書きました。この中身を Issue に貼ってください。", path=args.out),
              file=sys.stderr)
    elif args.format == "json":
        trace_json.print_json(rep, indent=True)     # Windows でも UTF-8 で出す
    else:
        sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
