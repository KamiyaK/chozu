# -*- coding: utf-8 -*-
"""chozu init — 設定TOMLの雛形自動生成

新しい帳票様式に対する設定を、白紙からではなく「叩き台」から始めるための
機能。生成物は推定を含むため、必ず chozu preview で答え合わせしてから
使うこと(実行エンジン側には推定は一切入らない)。

2つの入力モード:
  1) 無印(ヒューリスティック):
       chozu init 帳票.xlsx -o 新様式.toml
     セクション見出し(「1.」等で始まる行)とラベル→値ペア(右隣/直下)を
     幾何的に推定する。精度は叩き台レベル。
  2) 教師シート(--annotated): 方式A+B
       chozu init 帳票.xlsx --annotated 教師.xlsx -o 新様式.toml
     代表1枚のコピーに注釈を付けたものを読む。
       方式A: 注目セルを塗る(色は何色でもよい)。対応は幾何で推定
              (同じ行の最も近い塗りセル→なければ同じ列の直下)。
              左/上がラベル、相手が値。
       方式B: セルコメントに @項目名 と書く(ラベルと値に同じタグ)。
              対応が明示され、タグ名がそのまま項目名になる。項目名は
              英数字でも日本語でもよい(@part_no、@品番)。
              役割の自動判定(非文字列=値、日本語比率が高い方=ラベル)が
              外れる配置では @項目名:L(ラベル)/@項目名:V(値)で明示する。
     AとBは併用可能。曖昧な箇所だけBで補足するのが推奨。

生成されるTOMLの各ルールには由来コメント(タグ指定/幾何推定/推定)が
付くので、信頼度の低い行から優先的にプレビューで確認する。
"""

from __future__ import annotations

import argparse
import logging
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from chozu import core, i18n
from chozu.i18n import tr

logger = logging.getLogger("chozu")

# セクション見出しのヒューリスティック: 「1.」「2、」「〈改正記録〉」等
_SECTION_RE = re.compile(r"^(\d+)\s*[\.。、]")
_BRACKET_RE = re.compile(r"^[〈<《].+[〉>》]$")
# 項目名には日本語も使える(@品番、@外径:V など)。\w は Unicode の文字・
# 数字・下線に当たる。全角の ＠ や ： は読む前に半角へ寄せる。
_TAG_RE = re.compile(r"@([\w\-]+)(:[LV])?")

#: セクション見出しを検出できなかったときに雛形へ置く、仮の見出し。
NO_SECTION_HEADER = "__セクション見出しなし__"

# 塗りとして無視する色(未設定・白・黒=罫線扱い)
_IGNORE_FILLS = {None, "00000000", "FFFFFFFF", "00FFFFFF", "FFFFFF", "0"}


def _is_marked(fill) -> bool:
    """教師シートの「注目セル」の塗りか(塗りなしと白は違う)。

    Excel のパレットの「白、背景1」は RGB ではなくテーマ色(0番)で入るので、
    RGB だけを見ると白く塗ったセルまで注目セルになる。同じ列の灰色
    (tint が負)は色として扱う。
    """
    if fill is None or fill.patternType != "solid":
        return False
    color = fill.fgColor
    kind = getattr(color, "type", None)
    if kind == "theme":
        return not (color.theme == 0 and (color.tint or 0) >= 0)
    if kind == "indexed":
        return color.indexed not in (1, 9)      # 旧パレットの白
    return getattr(color, "rgb", None) not in _IGNORE_FILLS


@dataclass
class InferredRule:
    section: int
    pattern: str
    offsets: tuple
    name: str
    source: str          # "タグ@xxx" / "幾何推定" / "推定(右隣)" など
    label_text: str
    occurrence: int = 1  # 同じ目印がセクション内に複数あるときの何番目か
    low_priority: Optional[str] = None
        # ラベルとして疑わしい理由(記号だけ・値に見える)。雛形では
        # コメントアウトした行で出す(捨てない)。教師シートの指定は対象外。


def _detect_sections(index: core.SheetIndex) -> list[tuple[str, int, int]]:
    """(見出しテキスト, セクション番号, 行) を検出する。"""
    found: list[tuple[str, int, int]] = []
    seq = 0
    for r in sorted(index.rows):
        cell = index.first_cell_of_row(r)
        if cell is None:
            continue
        text = cell[1]
        m = _SECTION_RE.match(text)
        if m:
            found.append((text, int(m.group(1)), r))
        elif _BRACKET_RE.match(text):
            seq = (found[-1][1] + 1) if found else 1
            found.append((text, seq, r))
    return found


def _section_of(row: int, sections: list[tuple[str, int, int]]) -> int:
    sec = 0
    for _, n, r in sections:
        if row >= r:
            sec = n
    return sec


def _occurrence(index: core.SheetIndex, sections: list, row: int, col: int,
                pattern: str) -> int:
    """このラベルセルが、セクション内で目印に当たるセルの何番目かを返す。

    同じラベルが1つのセクションに複数ある帳票では、目印だけ書くと全ての
    ルールが1つ目のセルに当たり、2つ目以降の項目にも1つ目の値が入る
    (NGにはならない)。抽出エンジンと同じ数え方 ―― セクションの範囲を
    行→列の順に見て、目印に前方一致するセルを数える ―― で順番を求め、
    雛形に occ として書き出す。
    """
    rx = re.compile(pattern)
    sec = _section_of(row, sections)
    n = 0
    for r in sorted(index.rows):
        if r > row:
            break
        if _section_of(r, sections) != sec:
            continue
        for c, v in index.rows[r]:
            if r == row and c >= col:
                break
            if rx.match(v):
                n += 1
    return n + 1


_WS_RE = re.compile(r"\s+")


def label_pattern(text: str) -> str:
    """ラベルの文字から mark(正規表現)を作る。

    空白類(半角・全角の空白、タブ、改行)は、そのまま写さずに \\s* にする。
    同じ様式でも、シートごとにラベルの途中の空白が違うことが多いため
    (「品 番」「品番」「品　番」)。それ以外の文字は re.escape する。
    """
    parts = [re.escape(p) for p in _WS_RE.split(str(text).strip())]
    return r"\s*".join(p for p in parts if p)


def low_priority_reason(text: str) -> Optional[str]:
    """ラベルとして疑わしい理由(疑わしくなければ None)。

    記号だけのセル(★ ? - - -)や、値に見えるセル(P-01)は、帳票の
    余白のゴミや明細の値であることが多い。ただし φ のような記号が本当に
    ラベルの帳票もあるので、捨てずに「優先度低」として雛形に残す
    (コメントアウトした行で出し、使うならコメントを外す)。
    """
    # 判定は core.text_shape 1か所(UNUSED の下ごしらえと同じもの)
    shape = core.text_shape(text)
    return {"blank": tr("空白だけ"), "symbol": tr("記号だけ"),
            "value": tr("値に見える")}.get(shape)


#: 項目名にするラベルの長さの上限。長い注意書きなどが、そのまま列名に
#: なるのを防ぐ。
_NAME_MAX = 30

#: 本体CSVの先頭に chozu が自分で付ける列(シート名・元ファイル)。同じ名前の
#: 項目を作ると、CSV を読む側で区別できなくなるので避ける。
_RESERVED_KEYS = ("report.sheet_name", "report.source_file")


def name_from_label(label: str) -> Optional[str]:
    """ラベルの文字から項目名(= CSVの列名)を作る。向かなければ None。

    空白は取り除く(「品  番」→「品番」)。英数字どうしの間の空白だけは、
    取ると単語がつながって読めなくなるので1つ残す(「Part  No」→「Part No」)。
    末尾のコロンは落とす。記号だけのラベルや、値に見えるラベルは None。
    """
    if low_priority_reason(label):
        return None
    text = re.sub(r"(?<=[A-Za-z0-9.])\s+(?=[A-Za-z0-9])", "\0", label.strip())
    text = _WS_RE.sub("", text).replace("\0", " ")
    text = re.sub(r"[\x00-\x1f\x7f]", "", text).rstrip("::").strip()
    return text[:_NAME_MAX].strip() or None


class _Namer:
    """重ならない項目名を付ける。

    ラベルから名前を作れればそれを使い、同じ名前が重なったら2つ目から
    _2, _3 を付ける。作れないときは field_01 のような連番にする。
    """

    def __init__(self, used=()):
        self._used = set(used)
        for lang in i18n.available_languages():
            self._used.update(i18n.t(k, lang=lang) for k in _RESERVED_KEYS)

    def __call__(self, label: str) -> str:
        base = name_from_label(label)
        if base is None:
            n = 1
            while (name := f"field_{n:02d}") in self._used:
                n += 1
        else:
            name, n = base, 2
            while name in self._used:
                name = f"{base}_{n}"
                n += 1
        self._used.add(name)
        return name


# ---------------------------------------------------------------------------
# ヒューリスティック推定(無印)
# ---------------------------------------------------------------------------

def infer_plain(index: core.SheetIndex) -> tuple[list, list[InferredRule]]:
    """塗りなしのシートからラベル→値を幾何推定する。"""
    sections = _detect_sections(index)
    header_rows = {r for _, _, r in sections}
    used_as_value: set[tuple[int, int]] = set()
    rules: list[InferredRule] = []
    namer = _Namer()

    for r in sorted(index.rows):
        if r in header_rows:
            continue
        cells = index.rows[r]
        for idx, (c, v) in enumerate(cells):
            raw = index.raw.get((r, c))
            if not isinstance(raw, str) or (r, c) in used_as_value:
                continue
            # 右隣(4列以内)の最初の非空セルを値候補に
            target = None
            for c2, _v2 in cells[idx + 1:]:
                if c2 - c <= 4:
                    target = (r, c2)
                    break
            src = "推定(右隣)"
            if target is None:  # 直下(2行以内)
                for dr in (1, 2):
                    below = dict(index.rows.get(r + dr, ()))
                    if c in below:
                        target = (r + dr, c)
                        src = "推定(直下)"
                        break
            if target is None:
                continue
            used_as_value.add(target)
            rules.append(InferredRule(
                section=_section_of(r, sections),
                pattern=label_pattern(v),
                offsets=(target[0] - r, target[1] - c),
                name=namer(v),
                source=src, label_text=v,
                occurrence=_occurrence(index, sections, r, c, label_pattern(v)),
                low_priority=low_priority_reason(v)))
    return sections, rules


# ---------------------------------------------------------------------------
# 教師シート(方式A: 塗り+幾何 / 方式B: @タグ)
# ---------------------------------------------------------------------------

def infer_annotated(teacher_path: Path, sheet: Optional[str],
                    index: core.SheetIndex,
                    ) -> tuple[list, list[InferredRule]]:
    """教師シートの塗り(A)とコメントタグ(B)からルールを推定する。"""
    try:
        from openpyxl import load_workbook
    except ImportError as e:  # pragma: no cover
        raise ImportError(
            tr(("教師シートの読み取りには openpyxl が必要です: pip "
                "install openpyxl"))) from e

    if not Path(teacher_path).is_file():
        raise core.SheetError(tr("教師ブックがありません: {teacher_path}",
                                 teacher_path=teacher_path))
    try:
        wb = load_workbook(teacher_path)
    except Exception as e:
        raise core.SheetError(
            tr(("{name}: 教師ブックを開けません({e})。xlsx "
                "/ xlsm 形式のブックを指定してください"),
               name=Path(teacher_path).name,
               e=e)) from e
    # 教師シートは、雛形の元にするシートと同じものを読む。以前は名前を
    # 省略すると「最後に開いていたシート」を読んでおり、元のブックの
    # 「先頭シート」とずれることがあった(セクション判定と注釈が別のシート
    # を見てしまう)。
    if sheet and sheet in wb.sheetnames:
        ws = wb[sheet]
    else:
        ws = wb.worksheets[0]
        if sheet:
            logger.warning(tr(("教師ブックにシート {0!r} がありません。先頭のシート "
                               "{1!r} を読みます。"), sheet, ws.title))
    sections = _detect_sections(index)

    tags: dict[str, list[tuple[int, int]]] = {}
    filled: list[tuple[int, int]] = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.comment:
                text = unicodedata.normalize("NFKC", cell.comment.text or "")
                found_tags = _TAG_RE.findall(text)
                for tag, role in found_tags:
                    tags.setdefault(tag, []).append(
                        (cell.row, cell.column, role.lstrip(":")))
                if "@" in text and not found_tags:
                    # 黙って無視すると「タグを付けたのに項目が出ない」理由が
                    # 分からない。読めなかったことを知らせる。
                    logger.warning(
                        tr("セル({0},{1})のコメントに @ がありますが、タグとして"
                           "読めません: {2!r}(@項目名 または @項目名:L / :V の形で"
                           "書いてください)", cell.row, cell.column,
                           text.strip()[:40]))
            if _is_marked(cell.fill):
                filled.append((cell.row, cell.column))

    rules: list[InferredRule] = []
    paired: set[tuple[int, int]] = set()

    # 方式B: タグ(対応が明示。項目名にもなる)
    def _jp_ratio(text: str) -> float:
        if not text:
            return 0.0
        jp = sum(1 for ch in text if ord(ch) > 0x2E80)
        return jp / len(text)

    for tag, cells in sorted(tags.items()):
        if len(cells) < 2:
            logger.warning(tr(("タグ @{0} はセルが1つだけです(ラベルと値の両方に付けてください)"
                               "。無視します。"), tag))
            continue
        if len(cells) > 2:
            logger.warning(
                tr("タグ @{0} が {1}個のセルに付いています。左上から2つ {2} "
                   "だけを使い、残りは無視します(ラベルと値の2つに付けて"
                   "ください)。", tag, len(cells),
                   ", ".join(f"({r},{c})" for r, c, _ in sorted(cells)[:2])))
        cells = sorted(cells)[:2]
        # ラベル/値の役割決定: ①:L/:V明示 ②非文字列は値
        # ③日本語比率が高い方がラベル ④同点なら左上がラベル
        a, b = cells
        roles = {a[2], b[2]}
        if "L" in roles or "V" in roles:
            label_cell = a if a[2] == "L" or b[2] == "V" else b
        else:
            va = ws.cell(a[0], a[1]).value
            vb = ws.cell(b[0], b[1]).value
            if not isinstance(va, str):
                label_cell = b
            elif not isinstance(vb, str):
                label_cell = a
            else:
                ra, rb = _jp_ratio(va), _jp_ratio(vb)
                label_cell = a if ra >= rb else b
        value_cell = b if label_cell is a else a
        (lr, lc), (vr, vc) = ((label_cell[0], label_cell[1]),
                              (value_cell[0], value_cell[1]))
        label = core.normalize_keep_kana(str(ws.cell(lr, lc).value or ""))
        rules.append(InferredRule(
            section=_section_of(lr, sections),
            pattern=label_pattern(label) if label else ".*",
            offsets=(vr - lr, vc - lc),
            name=tag, source=f"タグ@{tag}", label_text=label,
            occurrence=(_occurrence(index, sections, lr, lc,
                                    label_pattern(label)) if label else 1)))
        paired.update({(lr, lc), (vr, vc)})

    # 方式A: 塗りセルを幾何でペアリング
    remain = [rc for rc in sorted(filled) if rc not in paired]
    remain_set = set(remain)
    namer = _Namer(r.name for r in rules)       # @タグの名前とは重ねない
    for rc in remain:
        if rc in paired:
            continue
        r, c = rc
        partner = None
        # 同じ行で最も近い右の塗りセル
        for c2 in range(c + 1, c + 8):
            if (r, c2) in remain_set and (r, c2) not in paired:
                partner = (r, c2)
                break
        if partner is None:  # 同じ列の直下
            for r2 in range(r + 1, r + 4):
                if (r2, c) in remain_set and (r2, c) not in paired:
                    partner = (r2, c)
                    break
        if partner is None:
            logger.warning(tr("塗りセル({0},{1})の相手が見つかりません。@タグでの明示を検討してください。", r, c))
            continue
        label = core.normalize_keep_kana(str(ws.cell(r, c).value or ""))
        rules.append(InferredRule(
            section=_section_of(r, sections),
            pattern=label_pattern(label) if label else ".*",
            offsets=(partner[0] - r, partner[1] - c),
            name=namer(label),
            source="幾何推定(塗り)", label_text=label,
            occurrence=(_occurrence(index, sections, r, c,
                                    label_pattern(label)) if label else 1)))
        paired.add(rc)
        paired.add(partner)

    return sections, rules


# ---------------------------------------------------------------------------
# TOML出力
# ---------------------------------------------------------------------------

def _toml_str(text: str) -> str:
    """TOML基本文字列としてのエスケープ(改行入りラベル対応)。"""
    text = (text.replace("\\", "\\\\").replace('"', '\\"')
                .replace("\n", "\\n").replace("\r", "\\r")
                .replace("\t", "\\t"))
    # 残りの制御文字はTOMLの文字列にそのまま置けない
    return re.sub(r"[\x00-\x1f\x7f]",
                  lambda m: "\\u%04x" % ord(m.group()), text)


def _toml_regex(pattern: str) -> str:
    """正規表現を TOML の文字列にする。

    リテラル文字列(シングルクォート)なら \\ をそのまま書けて読みやすい
    (AGENT_REFERENCE / USER_GUIDE の推奨と同じ)。' や制御文字を含む
    ときだけ、基本文字列(ダブルクォート)でエスケープする。
    """
    if "'" not in pattern and not re.search(r"[\x00-\x1f\x7f]", pattern):
        return f"'{pattern}'"
    return f'"{_toml_str(pattern)}"'


_BARE_KEY_RE = re.compile(r"[A-Za-z0-9_-]+")


def _toml_key(name: str) -> str:
    """テーブル名として書ける形にする(英数字以外を含む名前は引用符で囲む)。"""
    if _BARE_KEY_RE.fullmatch(name):
        return name
    return f'"{_toml_str(name)}"'


def emit_toml(profile_name: str, sections: list,
              rules: list[InferredRule]) -> str:
    max_sec = max([n for _, n, _ in sections] + [0])
    no_sections = not sections
    if no_sections:
        # chozu はセクション見出しを1つ以上必要とする。見出しの無い帳票でも
        # そのまま読み込める雛形にするため、どのセルにも一致しない仮の
        # 見出しを置く(全項目がセクション0 = 先頭からの範囲として扱われる)。
        sections = [(NO_SECTION_HEADER, 1, 0)]
        max_sec = 1
    lines = [
        tr("# chozu init による自動生成。推定を含むため、必ず"),
        tr("#   chozu preview <帳票.xlsx> ") + profile_name +
        tr(" --toml <このファイル>"),
        tr("# で答え合わせしてから使うこと。"),
        "#",
        tr(("# v4形式(mark=目印, at=相対位置, name=項目名)"
            "。列見出しは name を")),
        tr(("# 使う。別名にしたい場合は column を足す。mode "
            "の既定は \"text\"、")),
        tr(("# occ の既定は 1、required の既定は true(いずれも省略可)"
            "。")),
        "",
        "[ini]",
        "schema_version = 4",
        "",
        f"[{_toml_key(profile_name)}]",
        "section_headers = [",
    ]
    if no_sections:
        lines.append(tr("  # セクション見出し(「1.」などで始まる行)を検出できませんでした。"))
        lines.append(tr("  # 見出しは1つ以上必要なので、一致しない仮の見出しを置いています。"))
        lines.append(tr("  # 帳票に区切りがあれば、その見出しの文字列に書き換えてください。"))
    spaced = any(_WS_RE.search(text.strip()) for text, _n, _r in sections
                 if text != NO_SECTION_HEADER)
    for text, n, _r in sections:
        if spaced and text != NO_SECTION_HEADER:
            text = _WS_RE.sub("", text)
        lines.append(f'  ["{_toml_str(text)}", {n}],')
    lines.append("]")
    if spaced:
        lines.append(tr("# 見出しの途中に空白があったので、空白を無視して照合する"))
        lines.append('header_match = "ignore_space"')
    lines.append(tr(("# output_columns は省略(rules の name "
                     "/ column から自動生成)")))
    lines.append("rules = [")
    for sec in range(max_sec + 1):
        lines.append(tr("  [ # セクション{sec}", sec=sec))
        for ir in rules:
            if ir.section != sec:
                continue
            dr, dc = ir.offsets
            pat = _toml_regex(ir.pattern)
            note = (ir.label_text.replace("\t", "\\t").replace("\n", "\\n")
                    .replace("\r", "\\r"))
            note = re.sub(r"[\x00-\x1f\x7f]", "?", note)
            # 同じ目印の2つ目以降は occ で取り分ける(1 は既定なので省略)
            occ = f", occ = {ir.occurrence}" if ir.occurrence > 1 else ""
            rule = (f'{{ mark = {pat}, at = [{dr}, {dc}], '
                    f'name = "{_toml_str(ir.name)}"{occ} }},')
            if ir.low_priority:
                # 捨てずに、コメントアウトして残す(使うならコメントを外す)
                lines.append(f'    # {rule}  # ' + tr(
                    "{source}・優先度低({reason}): {note}",
                    source=ir.source, reason=ir.low_priority, note=note))
            else:
                lines.append(f'    {rule}  # {ir.source}: {note}')
        lines.append("  ],")
    lines.append("]")
    lines.append('ignore_words = [' + ", ".join(
        "[]" for _ in range(max_sec + 1)) + "]")
    lines.append("")
    return "\n".join(lines)


@dataclass(frozen=True)
class DraftResult:
    """設定の下書きを作った結果。rules が空なら、ファイルは書いていない。"""

    out: Path
    sheet: str
    profile_name: str
    sections: list
    rules: "list[InferredRule]"


def make_draft(excel: "str | Path", out: "str | Path", *,
               sheet: Optional[str] = None,
               annotated: "str | Path | None" = None,
               profile_name: str = "NEW") -> DraftResult:
    """帳票から設定TOMLの下書きを作って書き出す(`chozu init` と GUI の共通部分)。

    sheet を省略すると先頭のシート。項目を1つも推定できなかったときは
    何も書かず、rules が空の結果を返す(伝え方は呼び出し側が決める)。
    """
    out_path = core.guard_output(out, excel, annotated)
    reader = core.WorkbookReader(excel, need_formats=False)
    if not reader.sheet_names:
        raise core.SheetError(tr("{name}: シートがありません", name=Path(excel).name))
    sheet = sheet or reader.sheet_names[0]
    index = reader.sheet_index(sheet)
    if annotated:
        sections, rules = infer_annotated(Path(annotated), sheet, index)
    else:
        sections, rules = infer_plain(index)
    if rules:
        out_path.write_text(emit_toml(profile_name, sections, rules),
                            encoding="utf-8")
    return DraftResult(out_path, sheet, profile_name, sections, rules)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description=tr("chozu init — 設定TOMLの雛形生成(要プレビュー確認)"))
    ap.add_argument("excel", help=tr("対象の帳票Excel"))
    ap.add_argument("--sheet", default=None, help=tr("対象シート(省略時は先頭)"))
    ap.add_argument("--annotated", default=None,
                    help=tr("教師シート(塗り/@タグ注釈付きのコピー)"))
    ap.add_argument("--profile-name", default="NEW", help=tr("プロファイル名"))
    ap.add_argument("-o", "--out", default="profile_draft.toml")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(message)s")

    name = args.profile_name
    if (not name.strip() or name in core.RESERVED_TABLES
            or any(ord(ch) < 0x20 for ch in name)):
        raise core.ProfileError(
            tr(("--profile-name {name!r} は使えません({v} "
                "は設定用の名前です)"),
               name=name,
               v=', '.join(sorted(core.RESERVED_TABLES))))
    res = make_draft(args.excel, args.out, sheet=args.sheet,
                     annotated=args.annotated, profile_name=name)
    sections, rules = res.sections, res.rules

    if not rules:
        logger.error(tr(("ルールを1件も推定できませんでした。--annotated "
                         "での注釈付けを検討してください。")))
        return 1

    n_tag = sum(1 for r in rules if r.source.startswith("タグ"))
    logger.info(tr("生成: {0} (セクション{1} / ルール{2}件: タグ{3}・推定{4})",
                   args.out, len(sections), len(rules), n_tag,
                   len(rules) - n_tag))
    logger.info(tr(("次: chozu check {0} → chozu preview "
                    "{1} {2} --toml {3}"), args.out, args.excel, args.profile_name, args.out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
