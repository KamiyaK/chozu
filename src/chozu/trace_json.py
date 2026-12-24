# -*- coding: utf-8 -*-
"""chozu — 抽出トレースの機械可読な書き出し(JSON / JSONL)

プレビューHTMLと **同じ SheetTrace** から作る。HTMLは判定を色・配置・
ツールチップに符号化するため、読み手はそこから意味を復元しなければ
ならない ―― こちらは復元の要らない素のデータを出す。

用途:
  - LLM/エージェントに「なぜ拾えなかったか」を直接読ませる
  - 手元のスクリプトで横断的に調べる(jq / grep)

方針:
  - 事実だけを出す(候補数・座標・値・NG種別)。「〜の可能性がある」と
    いった推測は入れない ―― 解釈は読む側の仕事で、混ぜると決定論という
    性質が濁る。
  - 既定は圧縮 + ensure_ascii=False。日本語を \\uXXXX に展開すると
    容量もトークン数も大きく増えるため。
  - 複数シートは JSONL(1行1シート)。巨大な単一JSONにすると先頭だけ
    見たいときも全体をパースする必要があり、途中で打ち切れない。

座標は 1 始まりの (行, 列)。A1 表記も併記する(人が読むときの手掛かり)。
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Optional

from chozu import core

#: 出力形式の版。読み手が構造の変化を検知できるようにする。
SCHEMA_VERSION = 1


def _a1(rc: "Optional[tuple]") -> Optional[str]:
    """(行, 列) を "B4" のようなA1表記にする。"""
    if not rc:
        return None
    r, c = rc[0], rc[1]
    name = ""
    while c > 0:
        c, rem = divmod(c - 1, 26)
        name = chr(ord("A") + rem) + name
    return f"{name}{r}"


def _cell(rc: "Optional[tuple]") -> Optional[dict]:
    if not rc:
        return None
    return {"row": rc[0], "col": rc[1], "a1": _a1(rc)}


def rule_to_dict(rt: "core.RuleTrace") -> dict:
    """1ルールの評価過程を辞書にする。

    candidates は「ランドマークに一致したセル」の全件。空(=候補0)なら
    値が空だったのではなく **そもそもラベルが見つかっていない** ことを
    意味する ―― 診断で最も効く情報なので必ず出す。
    """
    return {
        "name": rt.rule.name,
        "section": rt.section,
        "pattern": rt.rule.pattern,
        "mode": core.MODE_LABELS.get(rt.rule.mode, str(rt.rule.mode)),
        "offsets": list(rt.rule.offsets),
        "occurrence": rt.rule.occurrence,
        "required": rt.rule.required,
        "output": rt.rule.output,
        "candidates": [
            {"row": r, "col": c, "a1": _a1((r, c)), "text": v}
            for r, c, v in rt.matches
        ],
        "candidate_count": len(rt.matches),
        "chosen": _cell(rt.chosen),
        "target_cells": [_cell(rc) for rc in rt.target_cells],
        "raw_value": rt.raw_value,
        "value": rt.cleaned_value if rt.cleaned_value is not None
        else rt.raw_value,
        "ng": rt.ng,
        # 値の申告。NG とは別に、黙って通さず知らせること。
        # value が空で notices に date-unconvertible があれば、
        # 「空欄だった」のではなく「値はあったが日付にできなかった」。
        "notices": [
            {"kind": n.kind, "row": n.row, "col": n.col,
             "a1": _a1((n.row, n.col)), "raw": n.raw, "output": n.output,
             "note": n.note}
            for n in getattr(rt, "notices", ())],
    }


def condition_to_dict(co: "core.CondOutcome") -> dict:
    """条件(when)1件の判定結果を辞書にする。"""
    return {
        "name": co.name,
        "composite": co.is_composite,
        "trigger_rule": co.rule or None,
        "trigger_value": co.trigger_value,
        "trigger_missing": co.trigger_missing,
        "test": co.test,
        "members": list(co.members),
        "holds": co.holds,
    }


def suggestion_to_dict(item: dict) -> dict:
    """NG1 のニアミス候補1件(preview.compute_suggestions の要素)。"""
    rc = (item["row"], item["col"])
    return {
        "row": rc[0], "col": rc[1], "a1": _a1(rc), "text": item["value"],
        "score": item["score"],
        # 元の目印に、このセルの文字列を選択肢として足したもの
        "proposed_mark": item["proposed"],
        # 提案した目印にすると、このセクションで新たに当たるセル
        "impact_count": item["impact_n"],
        "impact": [{"row": r, "col": c, "a1": _a1((r, c)), "text": v}
                   for r, c, v in item["impact"]],
    }


def header_suggestion_to_dict(item: dict) -> dict:
    """見出しのニアミス候補1件(preview.compute_header_suggestions の要素)。"""
    rc = (item["row"], item["col"])
    return {
        "row": rc[0], "col": rc[1], "a1": _a1(rc), "text": item["value"],
        "similar_to": item["header"], "score": item["score"],
        # section_headers に足す1行(TOML)
        "proposed_header": item["proposed"],
    }


def sheet_to_dict(trace: "core.SheetTrace",
                  profile: "Optional[core.Profile]" = None,
                  source: "Optional[str]" = None,
                  suggestions: "Optional[dict]" = None,
                  header_suggestions: "Optional[dict]" = None) -> dict:
    """1シート分のトレースを辞書にする(JSONL の1行に相当)。

    suggestions / header_suggestions を渡すと(--suggest)、NG1 のルールと
    見出しが取れなかったセクションに、ニアミス候補を suggestions として
    付ける。**これだけは事実ではなく推定** ―― 文字列の類似で拾うので、
    無関係なセルを挙げることがある。他のキーと混ざらないよう、渡された
    ときだけ、該当する要素にだけ付ける。
    """
    rules = [rule_to_dict(rt) for rt in trace.rule_traces]
    if suggestions is not None:
        for i, items in suggestions.items():
            rules[i]["suggestions"] = [suggestion_to_dict(x) for x in items]
    out: dict[str, Any] = {
        "schema": SCHEMA_VERSION,
        "sheet": trace.sheet,
        "sections": [
            {"index": i, "name": (profile.section_names[i]
                                  if profile and i < len(profile.section_names)
                                  else str(i)),
             "start_row": r0, "end_row": r1,
             # 救済されたセクションは範囲を持つが、見出しは見つかっていない
             "detected": r0 <= r1 and i not in trace.rescued,
             "rescued": i in trace.rescued}
            for i, (r0, r1) in enumerate(trace.ranges)
        ],
        "rules": rules,
        "conditions": [condition_to_dict(c) for c in trace.conditions],
        "unused": [
            {"section": sec, "row": r, "col": c, "a1": _a1((r, c)), "text": v,
             "shape": core.text_shape(v)}
            for sec, cells in sorted(trace.unused.items())
            for r, c, v in cells
        ],
        "ignored": [
            {"section": sec, "row": r, "col": c, "a1": _a1((r, c)), "text": v}
            for sec, cells in sorted(trace.ignored.items())
            for r, c, v in cells
        ],
    }
    if header_suggestions is not None:
        for sec, items in header_suggestions.items():
            out["sections"][sec]["suggestions"] = [
                header_suggestion_to_dict(x) for x in items]
    if suggestions is not None or header_suggestions is not None:
        out["suggest"] = True       # 候補0件でも「計算はした」と分かる
    if source:
        out["source"] = source
    if profile is not None:
        out["profile"] = profile.name
        if profile.stamp is not None:
            # どの設定で出したトレースかを1行の中に残す(取り違え検知)。
            # 人に渡すことのあるファイルなので、フォルダの場所は書かない
            out["config"] = {"path": profile.stamp.name,
                             "mtime": profile.stamp.mtime,
                             "digest": profile.stamp.digest}
    return out


def dumps(obj: Any, *, indent: bool = False) -> str:
    """chozu の既定でJSON文字列にする。

    ensure_ascii=False は必須 ―― 日本語を \\uXXXX に展開すると容量が
    大きく増え、読み手のトークン消費も悪化する。
    """
    if indent:
        return json.dumps(obj, ensure_ascii=False, indent=2)
    return json.dumps(obj, ensure_ascii=False, separators=(",", ":"))


def print_json(obj: Any, *, indent: bool = False, stream=None) -> None:
    """JSONを標準出力へ **UTF-8固定で** 書く。

    print() は出力先の文字コードに従うため、Windows でパイプやファイルへ
    流すと cp932 になる。受け手(エージェントや他のツール)は JSON を UTF-8
    として読むので、日本語を含む出力が読めなくなる ―― cp932 に無い文字が
    あれば出力の途中で落ちる。JSON だけは環境に依らず UTF-8 で出す。
    """
    stream = sys.stdout if stream is None else stream
    text = dumps(obj, indent=indent) + "\n"
    buffer = getattr(stream, "buffer", None)
    if buffer is None:              # バイト列を書けない出力先(差し替え時など)
        stream.write(text)
        return
    stream.flush()
    buffer.write(text.encode("utf-8"))
    buffer.flush()


def write_traces(path: "str | Path", records: "list[dict]", *,
                 jsonl: bool = True, indent: bool = False) -> Path:
    """トレースを書き出す。

    jsonl=True(既定): 1行1シート。必要な行だけ読める・追記できる・
        途中で打ち切れるので、シート数が多いときはこちらが扱いやすい。
    jsonl=False: 全体を1つのJSON配列にする(1〜数シートの受け渡し向け)。
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        if jsonl:
            for rec in records:
                f.write(dumps(rec) + "\n")
        else:
            f.write(dumps(records, indent=indent))
            f.write("\n")
    return path
