# -*- coding: utf-8 -*-
"""chozu — 抽出1回分の結果を、機械可読な1つの辞書にまとめる

`chozu extract --format json` の出力。ダッシュボード(GUI)が見せている
内容 ―― カバレッジ、NG件数、当たらないルール、候補が複数あるルール、
繰り返し取りこぼしている位置、様式の違うシート ―― を、画面なしで読める
ようにする。

方針は trace_json と同じ:
  - 事実だけを出す。「原因はこれだろう」といった推測は入れない。
  - 個々のシートの詳細は入れない(それは `chozu preview --format jsonl`
    の役目)。ここは「次にどこを見るべきか」を決めるための要約。
  - 件数の多い一覧は上限で切り、切ったことを truncated で示す。
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Optional

import chozu
from chozu import core

#: 出力形式の版。
SCHEMA_VERSION = 1

#: 一覧に載せる件数の上限。
MAX_NG_SHEETS = 50
MAX_UNUSED_SPOTS = 30
MAX_OUTLIERS = 20
MAX_VALUES = 5

_REQUIRED = ("NG1", "NG2")
_OPTIONAL = ("NG11", "NG12")


def _rate(x: float) -> float:
    return round(x, 4)


def coverage_dict(cov: "Optional[core.Coverage]") -> Optional[dict]:
    if cov is None:
        return None
    return {
        "sheets_total": cov.sheets_total,
        "sheets_clean": cov.sheets_clean,
        "clean_rate": _rate(cov.clean_rate()),
        "required_total": cov.req_total,
        "required_filled": cov.req_filled,
        "fill_rate": _rate(cov.fill_rate()),
        "optional_total": cov.opt_total,
        "optional_filled": cov.opt_filled,
        "unused": cov.unused,
        "conditions": [
            {"name": c.name, "holds": c.holds, "fails": c.fails,
             "trigger_missing": c.missing}
            for c in cov.conditions],
        # 値の申告(NG とは別。日付でない数値を日付にした、表せない値を
        # 空にした等)。種別は core.NOTICE_KINDS を参照
        "notices": [{"kind": k, "rule": r, "count": n}
                    for k, r, n in getattr(cov, "notices", ())],
    }


def _shapes(ngs) -> dict:
    out = {k: 0 for k in core.TEXT_SHAPES}
    for n in ngs:
        if n.ng_type == "UNUSED":
            out[core.text_shape(n.pattern)] += 1
    return out


def ng_dict(ngs: "list[core.NgRecord]") -> dict:
    s = core.summarize_ngs(ngs)
    by_type = {t: s.by_type.get(t, 0)
               for t in ("NG1", "NG2", "NG11", "NG12", "UNUSED")}
    sheets = s.top_sheets()
    return {
        "required": sum(by_type[t] for t in _REQUIRED),
        "optional": sum(by_type[t] for t in _OPTIONAL),
        "unused": by_type["UNUSED"],
        # UNUSED を文字の種類だけで分けた件数(判断カードの下ごしらえ。意味は推し量らない)
        "unused_by_shape": _shapes(ngs),
        "by_type": by_type,
        "by_item": [{"name": n, "count": c} for n, c in s.top_items()],
        # 必須NG・任意NGの多い順(UNUSED は数えない)
        "worst_sheets": [{"sheet": n, "count": c}
                         for n, c in sheets[:MAX_NG_SHEETS]],
        "worst_sheets_truncated": len(sheets) > MAX_NG_SHEETS,
    }


def rule_dict(st) -> dict:
    """ルール1本の成績。flags は機械的に判定できる事実の名前。

    dead      … 全シートで目印が一度も当たっていない
    ambiguous … 目印の候補が2つ以上あったシートがある
    constant  … 2シート以上で値が取れ、すべて同じ値だった
    """
    flags = [name for name, on in (("dead", st.is_dead()),
                                   ("ambiguous", st.is_ambiguous()),
                                   ("constant", st.is_constant())) if on]
    out: dict[str, Any] = {
        "name": st.display_name,
        "section": st.section_name,
        "pattern": st.pattern,
        "sheets": st.sheets,
        "hits": st.hits,
        "filled": st.filled,
        "candidates": {"zero": st.cand_zero, "one": st.cand_one,
                       "many": st.cand_many, "max": st.cand_max},
        "distinct_values": st.distinct_values(),
        "flags": flags,
    }
    if st.values_truncated:
        out["values_truncated"] = True
    if flags:
        # 要注意のものだけ、手掛かりになる実例を付ける
        out["top_values"] = [{"value": v, "count": n}
                             for v, n in st.top_values(MAX_VALUES)]
        if st.missing_sheets:
            out["missing_sheets"] = list(st.missing_sheets)
        if st.multi_sheets:
            out["multi_sheets"] = list(st.multi_sheets)
    return out


def stats_dict(stats) -> Optional[dict]:
    """分析用集計(--no-stats のときは None)。"""
    if stats is None:
        return None
    rules = [rule_dict(st) for st in stats.rule_list()]
    spots = stats.top_unused_spots()
    outliers = stats.outlier_sheets()
    return {
        "attention": {
            "dead": [r["name"] for r in rules if "dead" in r["flags"]],
            "ambiguous": [r["name"] for r in rules
                          if "ambiguous" in r["flags"]],
            "constant": [r["name"] for r in rules
                         if "constant" in r["flags"]],
        },
        "rules": rules,
        # 同じ位置で繰り返し余っているセル(ルールの書き漏らしの候補)
        "unused_spots": [
            {"a1": s.a1, "row": s.row, "col": s.col, "count": s.count,
             "samples": list(s.samples), "row_label": s.label_hint}
            for s in spots[:MAX_UNUSED_SPOTS]],
        "unused_spots_truncated": (len(spots) > MAX_UNUSED_SPOTS
                                   or stats.unused_truncated),
        # 多数派と違う欠落の仕方をしたシート(別様式の混入の候補)
        "outlier_sheets": [
            {"sheets": list(samples), "missing_rules": list(sig),
             "count": n, "share": _rate(share)}
            for samples, sig, n, share in outliers[:MAX_OUTLIERS]],
        "outlier_sheets_truncated": (len(outliers) > MAX_OUTLIERS
                                     or stats.signatures_truncated),
    }


def outside_dict(outside: "list[core.OutsideCells]") -> dict:
    """max_row / max_col の外で読まなかった値。無ければ 0 件と書く。値は出さない。"""
    return {
        "sheets": len(outside),
        "cells": sum(o.cells for o in outside),
        "first": [{"sheet": o.sheet, "a1": o.a1, "cells": o.cells}
                  for o in outside[:MAX_NG_SHEETS]],
        "first_truncated": len(outside) > MAX_NG_SHEETS,
    }


def _file_entry(source: Path, *, csv: Optional[Path], ng_csv: Optional[Path],
                sheets_done: int, sheets_skipped: int, elapsed: float,
                ngs, coverage, stats, skipped_sheets, outside) -> dict:
    return {
        "source": str(source),
        "csv": str(csv) if csv else None,
        "ng_csv": str(ng_csv) if ng_csv else None,
        "sheets_done": sheets_done,
        "sheets_skipped": sheets_skipped,
        "skipped_sheets": list(skipped_sheets),
        "outside_limits": outside_dict(outside),
        "elapsed_sec": round(elapsed, 3),
        "coverage": coverage_dict(coverage),
        "ng": ng_dict(ngs),
        "stats": stats_dict(stats),
    }


def _notice_totals(files: list) -> dict:
    """値の申告を種別ごとに合計する(件数0の種別は出さない)。"""
    out: dict[str, int] = {}
    for f in files:
        for n in (f.get("coverage") or {}).get("notices", ()):
            out[n["kind"]] = out.get(n["kind"], 0) + n["count"]
    return {k: out[k] for k in core.NOTICE_KINDS if k in out}


def _envelope(profile: "Optional[core.Profile]", files: list,
              failed: list, **extra) -> dict:
    out: dict[str, Any] = {
        "schema": SCHEMA_VERSION,
        "kind": "extract_result",
        "chozu_version": chozu.__version__,
        "profile": profile.name if profile is not None else None,
    }
    if profile is not None and profile.stamp is not None:
        out["config"] = {"path": profile.stamp.path,
                         "mtime": profile.stamp.mtime,
                         "digest": profile.stamp.digest}
    out["totals"] = {
        "files": len(files),
        "failed": len(failed),
        "sheets_done": sum(f["sheets_done"] for f in files),
        "ng_required": sum(f["ng"]["required"] for f in files),
        "ng_optional": sum(f["ng"]["optional"] for f in files),
        "unused": sum(f["ng"]["unused"] for f in files),
        "notices": _notice_totals(files),
        "sheets_skipped": sum(f["sheets_skipped"] for f in files),
        "outside_limits": sum(f["outside_limits"]["cells"] for f in files),
    }
    out.update(extra)
    out["files"] = files
    out["failed"] = [{"source": str(p), "error": msg} for p, msg in failed]
    return out


def from_run(source: Path, run: "core.RunResult") -> dict:
    """run_extraction(1ブック)の結果から。"""
    entry = _file_entry(source, csv=run.csv_path, ng_csv=run.ng_path,
                        sheets_done=run.sheets_done,
                        sheets_skipped=run.sheets_skipped,
                        elapsed=run.elapsed_sec, ngs=run.ngs,
                        coverage=run.coverage, stats=run.stats,
                        skipped_sheets=run.skipped_sheets,
                        outside=run.outside_limits)
    return _envelope(run.profile, [entry], [])


def from_batch(res: "core.BatchResult") -> dict:
    """run_batch(複数ブック)の結果から。"""
    files = []
    profile = None
    for source, wb in res.succeeded:
        profile = wb.profile
        csv, ng_csv = res.outputs.get(source, (res.merged_csv, res.merged_ng))
        files.append(_file_entry(
            source, csv=csv, ng_csv=ng_csv, sheets_done=wb.sheets_done,
            sheets_skipped=wb.sheets_skipped, elapsed=wb.elapsed_sec,
            ngs=wb.ngs, coverage=wb.coverage, stats=wb.stats,
            skipped_sheets=wb.skipped_sheets, outside=wb.outside_limits))
    extra = {}
    if res.merged_csv is not None:
        extra["merged_csv"] = str(res.merged_csv)
        extra["merged_ng_csv"] = str(res.merged_ng)
    return _envelope(profile, files, res.failed, **extra)


def should_fail(report: dict, fail_on: Optional[str]) -> bool:
    """--fail-on の判定。ng=必須NGあり / any=任意NGも含めてあり。"""
    if not fail_on:
        return False
    t = report["totals"]
    if t["ng_required"]:
        return True
    return fail_on == "any" and bool(t["ng_optional"])
