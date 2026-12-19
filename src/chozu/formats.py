# -*- coding: utf-8 -*-
"""chozu — 表示形式(number format)の実態調査(診断専用)

目的: 「表示形式の再現(mode="format")をどこまで対応すべきか」を、推測では
なく **実際の帳票にある書式の分布** で判断するための調査ツール。

抽出の挙動は一切変えない。読むだけ。

どの書式を再現するかは core.should_apply_format が決める(引用リテラル・
エスケープ・小数/桁区切り/パーセントの数値書式は再現し、日付・指数・分数・
条件付きなど解釈できない書式は素の値のまま出す)。その線引きを見直すには、
次の3点が要る:

  1. 実帳票にどの書式が何件あるか
  2. そのうち、いま再現されているもの・素の値のまま出ているものはどれか
  3. 素の値のまま出ている書式は、なぜ再現できないのか(指数・分数・和暦など)

このモジュールはその3点を出す。「再現されるかどうか」は必ず core の判断を
そのまま使う ―― 調査側で判定を書き直すと実装とずれ、判断材料のはずの
調査結果が実際の挙動と食い違う(過去に2度起きた)。
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path
from typing import Optional

from chozu import core
from chozu.i18n import tr

_NS = core._NS
_CELL_REF_RE = core._CELL_REF_RE

#: Excel組み込みの numFmtId → 書式文字列。styles.xml に定義が書かれないため
#: 表として持つ必要がある(未定義IDは「不明」として扱う)。
BUILTIN_FORMATS: dict[int, str] = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
    14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
    22: "m/d/yy h:mm",
    37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0",
    48: "##0.0E+0", 49: "@",
}

#: format_number / _render_number_token が解釈できる文字。
#: これ以外を含む書式は、数値として整形すると誤変換になりうる。
_SAFE_NUMBER_CHARS = set("0#?.,%")

#: 明らかに解釈できないと分かっているトークン(誤変換の実例つき)
_KNOWN_UNSUPPORTED = [
    # 判定は上から順。日付・時刻を分数より先に見る("/" は日付書式にも
    # 現れるため、順序を誤ると yyyy/mm/dd が分数と判定される)。
    (re.compile(r"ggg|g+e"), "和暦",
     '西暦の日付(2026-04-01 の形)で出る。和暦にはならない'),
    (re.compile(r"\[[hHmMsS]+\]"), "経過時間書式",
     '「46113 days, 12:00:00」の形で出る。日付ではない'),
    (re.compile(r"(?=.*(?:[yY]{2,}|[mM]{3,}|[dD]{2,}))(?=.*(?:[hH]{1,2}\s*:))"),
     "日付時刻書式", '2026-04-01 12:00:00 の形で出る。日付だけなら mode="date"'),
    (re.compile(r"[yY]{2,}|[mM]{3,}|[dD]{2,}"), "日付書式",
     '2026-04-01 の形で出る。mode="date" を使うべき対象'),
    (re.compile(r"[hHsS]{1,2}\s*:|:\s*[mMsS]{2}|AM/PM"), "時刻書式",
     '12:00:00 の形で出る。日付ではない'),
    (re.compile(r"[Ee][+-]?0"), "指数表記", "0.000123 → 0.0001(桁が消える)"),
    (re.compile(r"\?\s*/\s*\?|[0#]\s*/\s*[0#?]"), "分数表記",
     "0.5 → 0(値が消える)"),
    (re.compile(r"\[\$[^\]]*\]"), "ロケール/通貨指定", "記号が落ちる"),
    # \x(エスケープ)は v0.22.1 で再現対応済みなので未対応から外した。
    # 残るのは配置指定(* 繰り返し, _ 幅合わせ)のみ。
    (re.compile(r"[*_]"), "配置指定", "指定が無視される"),
]


def _reproduced(fmt: Optional[str]) -> bool:
    """実際に再現されるか(抽出側の判断をそのまま使う)。

    調査側で判定を書き直すと実装とずれて、直したはずの書式が
    「誤変換の恐れ」に出続ける。必ず core の判断を参照する。
    """
    return core.should_apply_format(fmt)


def classify(fmt: Optional[str]) -> tuple[str, str]:
    """書式を分類して (種別, 理由) を返す。

    種別:
      literal   … **現在すでに再現対象**(引用リテラル付き、または色・配置・
                  ロケールだけの指定が付いた数値書式)
      numeric   … 数値トークンのみ。絞り込みを外せば正しく再現できる
      risky     … 解釈できないトークンを含む。外すと **誤変換になる**
      plain     … General など、整形しても素の値と同じ
      unknown   … 書式が取得できない
    """
    if not fmt:
        return "unknown", tr("書式が取得できない")
    section = fmt.split(";")[0]           # 正数用の第1セクションのみ見る

    for rx, label, harm in _KNOWN_UNSUPPORTED:
        label, harm = tr(label), tr(harm)   # 表は日本語の原文で持ち、使うときに訳す
        # 引用リテラルの中身は文字としてそのまま出るので判定から除く
        stripped = re.sub(r'"[^"]*"', "", section)
        if rx.search(stripped):
            if _reproduced(fmt):
                # 配置指定(_ *)やロケール指定([$-411])は値を変えないので、
                # リテラル付きの書式なら core はそのまま再現している。
                # ここを「非適用」と表示すると実際の挙動と食い違う。
                if '"' in section or "\\" in section:
                    return "literal", tr("リテラル + 数値トークン({label}は無視)", label=label)
                return "literal", tr("数値トークン({label}は無視)", label=label)
            return "risky", tr("{label}({harm})", label=label, harm=harm)

    # 引用リテラルとエスケープ(\x)はどちらも「そのまま出る文字」。
    # 判定からは取り除き、残りが数値トークンだけかを見る。
    has_literal = '"' in section or "\\" in section
    body = re.sub(r'"[^"]*"|\\.', "", section)
    if not re.search(r"[0#?]", body):
        return ("literal", tr("リテラルのみ")) if has_literal else ("plain", tr("整形不要"))

    unknown_chars = {ch for ch in body if not ch.isspace()
                     and ch not in _SAFE_NUMBER_CHARS}
    if unknown_chars:
        if _reproduced(fmt):
            # [Red] のような色指定など。値は変えないので core は再現している。
            if has_literal:
                return "literal", tr("リテラル + 数値トークン(色などの指定は無視)")
            return "literal", tr("数値トークン(色などの指定は無視)")
        return "risky", tr("未知の記号 {v}", v=''.join(sorted(unknown_chars)))
    if has_literal:
        return "literal", tr("リテラル + 数値トークン")
    if not _reproduced(fmt):
        # 純粋な数値書式だが再現対象外。実データでは "0"(整数丸め)が該当し、
        # 適用すると 211.2 → 211 と有効数字が落ちるため意図的に外している。
        return "rounding", tr("整数への丸めのみ(有効数字が落ちるため適用しない)")
    return "numeric", tr("数値トークンのみ")


class FormatSurvey:
    """1ブック分の書式調査結果。"""

    def __init__(self, path: Path):
        self.path = Path(path)
        self.counts: Counter = Counter()          # 書式 → セル数
        self.samples: dict[str, list] = {}        # 書式 → 値の例
        # 日付・時刻の書式の例のセル位置(書式 → [(シート名, 行, 列), ...])。
        # 抽出と同じ読み方(calamine)で読み直して current を作るために使う。
        self.sample_cells: dict[str, list] = {}
        self.sheets: Counter = Counter()          # 書式 → シート数
        self.error: Optional[str] = None

    def _typed_values(self) -> dict:
        """日付・時刻の書式の例を、抽出と同じ読み方で読んだ値。

        styles とシートの XML からはシリアル値しか分からない。抽出では
        calamine が日付・時刻・経過時間の型にして返す(1904年日付システム
        もここで扱われる)ので、同じ WorkbookReader で読み直す。
        戻り値: {(シート名, 行, 列): 値}
        """
        want: dict[str, set] = {}
        for cells in self.sample_cells.values():
            for sheet, r, c in cells:
                want.setdefault(sheet, set()).add((r, c))
        if not want:
            return {}
        out = {}
        try:
            reader = core.WorkbookReader(self.path, need_formats=False)
            for sheet, rcs in want.items():
                index = reader.sheet_index(sheet)
                for rc in rcs:
                    if rc in index.raw:
                        out[(sheet,) + rc] = index.raw[rc]
        except Exception:   # 調査用。読めなければシリアル値のまま出す
            return out
        return out

    def rows(self) -> list[dict]:
        """書式ごとの1行データ(件数の多い順)。"""
        typed = self._typed_values()
        out = []
        for fmt, n in self.counts.most_common():
            kind, why = classify(fmt)
            samples = self.samples.get(fmt, [])[:3]
            # 実際の出力(core の判断をそのまま使う)と、書式を当てない場合の値。
            # 両者が違う = その書式が意味を持って効いている。
            # 日付・時刻の書式は、抽出が実際に受け取る値(日付型など)で作る。
            cells = self.sample_cells.get(fmt, [])
            vals = [typed.get(cells[i], v) if i < len(cells) else v
                    for i, v in enumerate(samples)]
            cur = [core.format_number(v, fmt) for v in vals]
            raw = [core.to_text(v) for v in samples]
            notices = [None] * len(samples)
            if cells:
                # 日付にできなかった例は、シリアル値のまま、値の申告と
                # 同じ種別名を理由として添える(date-unconvertible など)
                d1904 = core.workbook_date1904(self.path)
                notices = [_date_sample_notice(s, v, d1904)
                           for s, v in zip(samples, vals)]
            out.append({
                "format": fmt, "cells": n, "sheets": self.sheets[fmt],
                "kind": kind, "reason": why,
                "applied": _reproduced(fmt),
                "samples": samples, "current": cur, "raw": raw,
                "notices": notices,
                "changes": cur != raw,
            })
        return out


_RELS_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_R_ID = ("{http://schemas.openxmlformats.org/officeDocument/2006/"
         "relationships}id")


def _sheet_names(z: zipfile.ZipFile) -> dict:
    """シートXMLのパス → シート名。読めなければ空(日付の読み直しをしない)。"""
    try:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    except (KeyError, ET.ParseError):
        return {}
    target = {}
    for rel in rels.iter(f"{_RELS_NS}Relationship"):
        tg = rel.get("Target", "")
        tg = tg.lstrip("/")
        if not tg.startswith("xl/"):
            tg = "xl/" + tg
        target[rel.get("Id")] = tg
    out = {}
    for sh in wb.iter(f"{_NS}sheet"):
        path = target.get(sh.get(_R_ID))
        if path:
            out[path] = sh.get("name")
    return out


def _cell_pos(ref: Optional[str]) -> "Optional[tuple[int, int]]":
    """"B3" → (3, 2)。"""
    if not ref:
        return None
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    if not m:
        return None
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return int(m.group(2)), col


def _date_sample_notice(serial, value, date1904: bool = False) -> Optional[str]:
    """日付・時刻の書式の例に添える理由(値の申告と同じ種別名)。

    抽出で日付・時刻の型にならなかった値(巨大な数など)と、負の数
    (calamine は 00:00:00 の時刻にしてしまう)は date-unconvertible。
    シリアル値 1〜60 は Excel の表示と1日ずれうるので date-serial-1900。
    """
    if isinstance(serial, bool) or not isinstance(serial, (int, float)):
        return None
    if serial < 0 or isinstance(value, (int, float)):
        return "date-unconvertible"
    if not date1904 and 1 <= int(serial) <= 60:    # 1900年日付システムだけの話
        return "date-serial-1900"
    return None


def survey_workbook(path: "str | Path",
                    max_samples: int = 5) -> FormatSurvey:
    """ブック内の数値セルの表示形式を数える。

    抽出には一切影響しない。styles.xml と各シートXMLを直接読む
    (NumberFormatReader と違い、**絞り込みをかけずに全書式**を集める)。
    """
    sv = FormatSurvey(path)
    p = Path(path)
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        sv.error = tr("{suffix} は対象外です(xlsx/xlsmのみ)", suffix=p.suffix)
        return sv
    try:
        with zipfile.ZipFile(p) as z:
            root = ET.fromstring(z.read("xl/styles.xml"))
            custom = {nf.get("numFmtId"): nf.get("formatCode", "")
                      for nf in root.iter(f"{_NS}numFmt")}
            xf_fmt: list[Optional[str]] = []
            cellxfs = root.find(f"{_NS}cellXfs")
            if cellxfs is not None:
                for xf in cellxfs.findall(f"{_NS}xf"):
                    fid = xf.get("numFmtId")
                    if fid in custom:
                        xf_fmt.append(custom[fid])
                    else:
                        try:
                            xf_fmt.append(BUILTIN_FORMATS.get(int(fid)))
                        except (TypeError, ValueError):
                            xf_fmt.append(None)

            names = [n for n in z.namelist()
                     if n.startswith("xl/worksheets/") and n.endswith(".xml")]
            sheet_of = _sheet_names(z)
            for name in names:
                seen_here: set = set()
                with z.open(name) as f:
                    for _ev, el in ET.iterparse(f, events=("end",)):
                        if el.tag != f"{_NS}c":
                            continue
                        s, t = el.get("s"), el.get("t")
                        if s is not None and (t is None or t == "n"):
                            try:
                                fmt = xf_fmt[int(s)]
                            except (IndexError, ValueError):
                                fmt = None
                            if fmt and fmt != "General":
                                sv.counts[fmt] += 1
                                seen_here.add(fmt)
                                vs = sv.samples.setdefault(fmt, [])
                                v = el.find(f"{_NS}v")
                                if len(vs) < max_samples and v is not None:
                                    # "5E-05" のように小数点の無い指数表記も
                                    # あるので、整数として読めなければ実数で読む
                                    try:
                                        vs.append(int(v.text))
                                    except (TypeError, ValueError):
                                        try:
                                            vs.append(float(v.text))
                                        except (TypeError, ValueError):
                                            pass
                                    pos = _cell_pos(el.get("r"))
                                    if (core.is_date_format(fmt) and pos
                                            and name in sheet_of):
                                        cl = sv.sample_cells.setdefault(fmt, [])
                                        # samples と同じ並びにそろえる
                                        while len(cl) < len(vs) - 1:
                                            cl.append(None)
                                        if len(cl) < len(vs):
                                            cl.append((sheet_of[name],) + pos)
                        el.clear()
                for fmt in seen_here:
                    sv.sheets[fmt] += 1
    except (KeyError, zipfile.BadZipFile, ET.ParseError) as e:
        sv.error = tr("読み取りに失敗しました: {e}", e=e)
    return sv


def summarize(surveys: "list[FormatSurvey]") -> dict:
    """複数ブックの調査を1つにまとめる(判断用の要約)。"""
    total: Counter = Counter()
    rows: dict[str, dict] = {}
    for sv in surveys:
        for r in sv.rows():
            k = r["format"]
            if k in rows:
                rows[k]["cells"] += r["cells"]
                rows[k]["sheets"] += r["sheets"]
            else:
                rows[k] = dict(r)
            total[r["kind"]] += r["cells"]
    ordered = sorted(rows.values(), key=lambda r: -r["cells"])
    return {
        "files": [str(s.path) for s in surveys],
        "by_kind": dict(total),
        "formats": ordered,
        # 判断材料の要点
        # 書式が効いているセル(値と表示が違うもの)
        "formatted_cells": sum(r["cells"] for r in ordered if r["changes"]),
        # 再現できず素の値になるセル(mode="date" 等の見直し候補)
        "not_applied_cells": sum(r["cells"] for r in ordered
                                 if not r["applied"]),
        "risky_cells": sum(r["cells"] for r in ordered
                           if r["kind"] == "risky"),
    }


_KIND_LABEL = {
    "literal": "再現済み",
    "numeric": "再現済み(数値)",
    "rounding": "丸めのみ・非適用",
    "risky": "非適用(解釈できない)",
    "plain": "影響なし",
    "unknown": "不明",
}


def render_text(rep: dict) -> str:
    """人が読む要約。"""
    out = []
    out.append(tr("対象ファイル: {v}件", v=len(rep['files'])))
    out.append("")
    out.append(tr("種別ごとのセル数:"))
    for kind in ("literal", "numeric", "rounding", "risky", "plain",
                 "unknown"):
        n = rep["by_kind"].get(kind, 0)
        if n:
            out.append(tr("  {v:20} {n:>8,} セル", v=tr(_KIND_LABEL[kind]), n=n))
    out.append("")
    out.append(tr("表示形式が効いているセル : {v:,}", v=rep['formatted_cells']))
    out.append(tr("素の値のまま出るセル     : {v:,}(うち日付等 {v2:,})",
                  v=rep['not_applied_cells'],
                  v2=rep['risky_cells']))
    out.append("")
    out.append(tr("{v:28} {v2:>8} {v3:20} 例(値 → 出力)", v=tr("書式"), v2=tr("セル数"), v3=tr("種別")))
    out.append("-" * 100)
    for r in rep["formats"]:
        ex = ""
        if r["samples"]:
            ex = (f"{r['raw'][0]!r} → {r['current'][0]!r}" if r["changes"]
                  else tr("{v!r}(素の値のまま)", v=r['current'][0]))
            nt = (r.get("notices") or [None])[0]
            if nt:
                ex += f" [{nt}]"
        out.append(f"{r['format'][:28]:28} {r['cells']:>8,} "
                   f"{tr(_KIND_LABEL[r['kind']]):20} {ex}")
        if r["kind"] == "risky":
            out.append(f"{'':28} {'':>8} └ {r['reason']}")
    return "\n".join(out)


def main(argv=None) -> int:
    import argparse
    import logging
    ap = argparse.ArgumentParser(
        prog="chozu formats",
        description=tr("帳票の表示形式(number format)を調査する(診断専用・抽出の挙動は変えません)"))
    ap.add_argument("excel", nargs="+", help=tr("対象のxlsx/xlsm(複数可)"))
    ap.add_argument("--format", choices=("text", "json"), default="text",
                    help=tr("出力形式(既定: text)"))
    ap.add_argument("--indent", action="store_true", help=tr("JSONを整形する"))
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(message)s")

    paths = core.expand_inputs(args.excel)
    surveys = [survey_workbook(p) for p in paths]
    for sv in surveys:
        if sv.error:
            core.logger.warning("%s: %s", sv.path.name, sv.error)
    rep = summarize([s for s in surveys if not s.error])
    if args.format == "json":
        from chozu import trace_json
        trace_json.print_json(rep, indent=args.indent)
    else:
        print(render_text(rep))
    return 0
