# -*- coding: utf-8 -*-
"""chozu — 帳票型Excelからの構造化データ抽出エンジン(コア)

「人間が読むために作られた」Excel帳票(ラベルの周囲に値が散在する様式)から、
ランドマーク(ラベルの正規表現)+相対位置の設定に基づいて値を抽出し、
CSVとして出力する。抽出は決定論的で、拾えなかった項目は全件レポートされる。

読み取りエンジン:
    python-calamine (Rust製。polars / fastexcel と同じ calamine エンジン)
    ※calamineはセルの表示形式を返さないため、MODE_FORMAT用に
      xlsx内のXML(styles.xml / sheetN.xml)を直接読む軽量パーサを併用する。
    依存: pip install python-calamine

主な構成:
    load_profile()   : TOMLからプロファイル(様式定義)を読み込み・検証
    WorkbookReader   : calamine + 表示形式パーサをまとめたリーダ
    SheetIndex       : シートグリッドの生値/正規化値キャッシュ
    extract_sheet()  : 1シート分のランドマーク検索と値抽出
    run_extraction() : 1ブック分の実行。CSV・NGレポート・特記事項CSVを出力

出力:
    output_<tag>.csv        … 抽出結果(ヘッダ1行 + シートごとに1行)
    output_<tag>_ng.csv     … 非検出/未使用レポート(NG1/NG2/NG11/NG12/UNUSED)

設定TOMLの構造(スキーマ v4):
    [ini]                      # メタ情報([meta] も可)
    schema_version = 4

    [プロファイル名]            # 様式1種類ごとに1テーブル(例: [SPEC])
    section_headers = [["1.部品", 1], ...]
        # セクション見出し文字列 → セクション番号。0番は先頭〜最初の見出し。
        # 同じ番号に複数の見出しを割り当ててもよい(表記揺れ対応)。その場合
        # プレビューの見出しには記述順で最初のものを使う。
    rules = [[...], ...]
        # セクションごとの抽出ルール群。1ルールはインラインテーブル:
        #   { mark = "幅", at = [0, 2], name = "width" }
        # キー: mark(目印の正規表現・必須) at(相対位置・必須)
        #       name(項目名・必須) mode("date"/"text"/"format"/"range"、既定text)
        #       occ(何番目の一致か、既定1) required(true/false/条件名、既定true)
        #       column(列見出し、省略時はname) sep(rangeモードの区切り文字)
    output_columns  = [["0.概要", ["発行日", ...]], ...]   # 省略可
        # 省略時は各ルールの column(無ければ name)から列見出しを自動生成。
    ignore_words    = [[...], ...]   # 未使用(UNUSED)から除外する語(セクション別)
    skip_sheets     = [...]          # 処理しないシート名
    value_replacements  = [["正規表現", "置換後"], ...]
    when            = 条件付き必須の定義([プロファイル.when.名前] テーブル)

CLI:
    python -m chozu.cli 入力.xlsx SPEC --toml 設定.toml
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import os
import logging
import re
import time
import tomllib
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
import math

from chozu.i18n import tr
from dataclasses import dataclass, field, replace
from datetime import date, datetime, timedelta
from datetime import time as dt_time
from decimal import (ROUND_HALF_EVEN, ROUND_HALF_UP, Context, Decimal,
                     InvalidOperation)
from pathlib import Path
from typing import Callable, Iterable, Iterator, NamedTuple, Optional

try:
    from python_calamine import CalamineWorkbook
except ImportError as e:  # pragma: no cover
    raise ImportError(
        tr(("python-calamine が必要です: pip install "
            "python-calamine"))
    ) from e

from chozu import text_normalize
from chozu.i18n import t as _t
from chozu.stats import RunStats

logger = logging.getLogger("chozu")


# ---------------------------------------------------------------------------
# 例外
# ---------------------------------------------------------------------------

class ChozuError(Exception):
    """chozu が送出する例外の基底クラス。

    ライブラリとして組み込む側は、これを捕捉すれば chozu 由来のエラーと
    自分のコードのバグを区別できる。
    """


class ProfileError(ChozuError, ValueError, KeyError):
    """設定(プロファイル)が不正、または見つからない。

    後方互換のため ValueError と KeyError も継承する
    (既存の except ValueError / except KeyError がそのまま動く)。
    """

    def __str__(self) -> str:  # KeyError 継承による引用符付き表示を抑止
        return self.args[0] if self.args else ""


class Cancelled(ChozuError):
    """利用者の指示で処理を中止した。

    エラーではなく「意図した中断」なので、CLI/GUI 側はこれを失敗として
    扱わない(ファイルも書かない)。
    """


class SheetError(ChozuError, RuntimeError):
    """シート/ブックの読み取り・処理に失敗した。"""


def _same_file(a: Path, b: Path) -> bool:
    try:
        if a.exists() and b.exists():
            return os.path.samefile(a, b)
        return (os.path.normcase(os.path.abspath(a))
                == os.path.normcase(os.path.abspath(b)))
    except OSError:
        return False


def guard_output(out: "str | Path", *inputs: "str | Path | None") -> Path:
    """出力先が入力ファイルと同じなら止める。

    `chozu init 帳票.xlsx -o 帳票.xlsx` のような取り違えで、帳票や設定を
    出力で上書きして壊さないための確認。出力先がフォルダの場合もここで
    伝える(そのまま開くと内部のエラーになる)。
    """
    out = Path(out)
    for src in inputs:
        if src is None:
            continue
        if _same_file(out, Path(src)):
            raise ChozuError(
                tr(("出力先が入力ファイルと同じです: {out}\n"
                    "上書きすると入力が失われるので中止しました。別の出力先を指定してください"),
                   out=out))
    if out.is_dir():
        raise ChozuError(
            tr("出力先がフォルダです: {out}\nファイル名まで指定してください", out=out))
    return out


def output_names(tag: str) -> "tuple[str, str]":
    """1つのタグから書き出すファイル名(本体CSV, NGレポート)。"""
    return f"output_{tag}.csv", f"output_{tag}_ng.csv"


#: Windowsのファイル名に使えない文字。Excelのシート名には < > " | が使える
#: ので、シート名をそのままファイル名にすると書き出せないシートが出る。
_UNSAFE_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_WINDOWS_RESERVED = frozenset(
    ["CON", "PRN", "AUX", "NUL"]
    + [f"COM{i}" for i in range(1, 10)] + [f"LPT{i}" for i in range(1, 10)])


def safe_filename(name: str) -> str:
    """シート名などをファイル名の一部として安全な形にする。

    問題の無い名前はそのまま返す(既存の出力名を変えない)。使えない文字を
    含む名前だけ、文字を `_` に置き換えたうえで元の名前から作った短い
    識別子を付ける ―― `a<b` と `a>b` が同じファイル名にならないように。
    """
    safe = _UNSAFE_FILENAME_RE.sub("_", name).rstrip(" .")
    if (safe == name and safe
            and safe.upper().split(".")[0] not in _WINDOWS_RESERVED):
        return name
    tag = hashlib.sha256(name.encode("utf-8", "replace")).hexdigest()[:6]
    return f"{safe or 'sheet'}_{tag}"


@dataclass(frozen=True)
class ConfigStamp:
    """実行に使った設定TOMLの素性(パス・更新日時・内容ハッシュ)。

    「編集したはずの設定が反映されていない」事故を検知するためのもの。
    出力(プレビューHTML / NGレポート / ログ)の先頭に刻んでおくと、
    成果物を見た瞬間に「どのファイルのどの版で出したか」が分かる。

    digest は内容のSHA-256の先頭12桁。ファイル名や更新日時が同じでも
    中身が違えば別の値になるので、取り違えと未保存の両方を捕まえられる。
    """

    path: str            # 絶対パス
    mtime: str           # 更新日時(ローカル時刻, "YYYY-MM-DD HH:MM:SS")
    digest: str          # 内容ハッシュの先頭12桁(sha256)
    size: int            # バイト数

    @property
    def name(self) -> str:
        """場所を除いたファイル名。人に渡すファイルにはこちらを書く。"""
        return Path(self.path).name

    def oneline(self, translate: bool = True) -> str:
        """1行表記。ログや出力の先頭に刻む用。

        ファイル(_ng.csv の1行目)に刻むときは translate=False で常に同じ
        文言にする。実行した環境の言語で出力ファイルの中身が変わらないように。
        ファイルにはフォルダの場所も書かない。渡したときに、PCのユーザー名や
        案件名が伝わるため。
        """
        if not translate:
            return f"{self.name} (更新 {self.mtime} / sha256:{self.digest})"
        return tr("{path} (更新 {mtime} / sha256:{digest})",
                  path=self.path,
                  mtime=self.mtime,
                  digest=self.digest)

    @staticmethod
    def of(toml_path: "str | Path") -> "Optional[ConfigStamp]":
        """設定ファイルから素性を作る。読めなければ None。"""
        p = Path(toml_path)
        try:
            data = p.read_bytes()
            st = p.stat()
        except OSError:
            return None
        return ConfigStamp(
            path=str(p.resolve()),
            mtime=time.strftime("%Y-%m-%d %H:%M:%S",
                                time.localtime(st.st_mtime)),
            digest=hashlib.sha256(data).hexdigest()[:12],
            size=len(data))


#: 出力ファイル名に付ける日時サフィックスの書式(ソート可能な形)。
TIMESTAMP_FMT = "%Y%m%d_%H%M%S"


def timestamp_suffix(when: Optional[float] = None) -> str:
    """出力ファイル名に付ける日時サフィックスを返す('20260722_153000')。"""
    return time.strftime(TIMESTAMP_FMT, time.localtime(when))


SUPPORTED_SCHEMA = 4

#: 設定TOMLの既定ファイル名。CLIとGUIで共通(--toml / 画面から変更可)。
#: ツール名と同じにしておくと、他ツールの設定と混在しても迷わない。
DEFAULT_TOML = "chozu.toml"
RESERVED_TABLES = frozenset({"ini", "meta", "rule_groups"})

# ---------------------------------------------------------------------------
# 検出モード
# ---------------------------------------------------------------------------

MODE_DATE = 0     # 日付セル(datetime / シリアル値を YYYY-MM-DD へ)
MODE_TEXT = 1     # 相対位置のセルを文字列で取得
MODE_FORMAT = 2   # 表示形式を再現(前置・後置の文字列リテラル両対応)
                  #   例: 値35 書式 0"mm"    → "35mm"
                  #       値35 書式 "φ12×"0 → "φ12×35"
MODE_FORMAT_ALT = 3  # MODE_FORMATの別名(旧: 前置文字列+数値)。処理は同一。
MODE_RANGE = 4    # 相対範囲内の全セルを区切り文字で連結

_VALID_MODES = (MODE_DATE, MODE_TEXT, MODE_FORMAT, MODE_FORMAT_ALT, MODE_RANGE)

#: v4のインラインテーブル形式で使うモード名 → 番号
MODE_NAMES = {"date": MODE_DATE, "text": MODE_TEXT, "format": MODE_FORMAT,
              "range": MODE_RANGE}

#: 番号 → モード名(MODE_NAMES の逆引き)。トレースのJSON出力など、
#: 内部の数値を外へ見せるときに使う。
MODE_LABELS = {v: k for k, v in MODE_NAMES.items()}

_INVALID_VALUES = frozenset({"None", "none", "NULL", "", " ", "　"})

#: 「そのまま出る文字」= 引用リテラル "..." またはエスケープ \x
_FMT_TEXT_RE = re.compile(r'"[^"]*"|\\.')

#: リテラルを除いた残りにこれらがあれば、数値として整形すると値が壊れる:
#: 指数(E+ / E-)、分数(/)、条件([>100] など)。リテラルの有無に関係なく
#: 再現対象から外す。色指定 [Red] や配置指定(_x / *x)は値を変えないので
#: ここには含めない。
_FMT_UNSAFE_RE = re.compile(r"[Ee][+-]|/|\[[<>=]")

#: format_number / _render_number_token が解釈できる数値トークンの文字。
#: これ以外を含む書式は整形すると誤変換になりうるので再現対象にしない。
_FMT_SAFE_NUMBER_CHARS = frozenset("0#?.,% ")


#: 落ちても値の意味が変わらない指定(書式の申告の許可リスト)。
#: format_number が使わずに残した文字のうち、これに当たらないものが
#: あれば「一部だけ再現した」(format-partial)として申告する。
#: 判定が粗い分は申告が出すぎる方向に倒れる(安全側)。
_FMT_HARMLESS_RE = re.compile(
    r"\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)\]"  # 色
    r"|\[\$-[0-9A-Fa-f]+\]"     # ロケールだけの指定([$-411])。記号を含む [$¥-411] は対象外
    r"|_.|\*.",                 # 配置(幅合わせ・繰り返し)
    re.IGNORECASE)


def _split_sections(fmt: str) -> list[str]:
    """書式を ; で区切る(引用リテラル・エスケープの中の ; は区切りにしない)。"""
    out, cur, i = [], [], 0
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            j = fmt.find('"', i + 1)
            j = len(fmt) - 1 if j < 0 else j
            cur.append(fmt[i:j + 1])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(fmt):
            cur.append(fmt[i:i + 2])
            i += 2
            continue
        if ch == ";":
            out.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
        i += 1
    out.append("".join(cur))
    return out


def format_plan(fmt: Optional[str]) -> "tuple[bool, Optional[str]]":
    """表示形式をどう扱うかの判断。(再現するか, 再現しないときの申告) を返す。

    再現するかどうかの判断はここ1か所だけ。should_apply_format も
    書式の申告(format-not-applied)もこの結果を使う(判断を2つに分けると、
    値は変わったのに申告が出ない、というずれが起きるため)。

    申告(format-not-applied)するのは、値の見せ方を指定しているのに
    再現できない書式: 指数・分数・条件付き、未知の記号(引用されていない
    通貨記号など)。色・配置・ロケールだけの指定は取り除いてから判定する。
    申告しないのは、General・@・"0" 単独(整数丸め)・数値の指定が無い書式と、
    日付・時刻の書式(こちらは format-date で別に申告する)。
    """
    if not fmt:
        return False, None
    if is_date_format(fmt):
        return False, None
    section = fmt.split(";")[0]
    # 色・配置・ロケールだけの指定は、値の意味を変えないので取り除いてから
    # 判定する([Red]#,##0 → #,##0、0.0_  → 0.0)。以前はこれらがあるだけで
    # 書式全体を再現せず、0.0_  の 10 が「10.0」でなく「10」になっていた。
    body = _FMT_HARMLESS_RE.sub("", _FMT_TEXT_RE.sub("", section))
    has_digits = re.search(r"[0#?]", body) is not None
    if _FMT_UNSAFE_RE.search(body):
        # リテラルが付いていても、数値部分が解釈できない書式は再現しない。
        # 以前はリテラルがあるだけで適用しており、分数 # ?/?"インチ" の
        # 0.5 が「0インチ」に、指数 0.00E+00"N" が桁の崩れた値になっていた。
        return False, "format-not-applied"
    if _FMT_TEXT_RE.search(section):
        return True, None                # リテラル/エスケープを含む
    if not has_digits:
        return False, None               # 数値プレースホルダが無い(General 等)
    if set(body) - _FMT_SAFE_NUMBER_CHARS:
        return False, "format-not-applied"  # 解釈できない記号を含む
    # ここまで来たら純粋な数値書式。整数丸めだけのものは対象外(申告もしない)。
    if re.search(r"[.,%]", body):
        return True, None
    return False, None


def should_apply_format(fmt: Optional[str]) -> bool:
    r"""この表示形式を MODE_FORMAT で再現すべきか。

    再現するのは次のどちらかを満たすものだけ:
      - そのまま出る文字(リテラル "..." / エスケープ \x)を含む
        → 0"mm" → 35mm、0"±"\1 → 590±1
      - 数値の見せ方が値と変わる書式(小数桁・桁区切り・パーセント)
        → 0.000 → 8.500、#,##0 → 1,234,567、0% → 20%

    再現しないもの(素の値をそのまま出す):
      - 日付・時刻書式  … 数値整形すると壊れる(is_date_format)
      - 指数・分数・条件付き書式など、解釈できない記号を含むもの
      - **整数への丸めだけを行う書式("0" 単独)**
        表示は 211.2 → 211 だが、有効数字が落ちる方が害が大きいと
        判断して対象外にした(実帳票の調査で 43セル/19シート)。
        小数桁指定 "0.0" は値の見せ方が変わらないため無害だが、
        "0" は情報が消えるため区別する。

    判断は format_plan にある(ここはその1つ目を返すだけ)。
    """
    return format_plan(fmt)[0]


# 正規化戦略は chozu.text_normalize に集約。core は再エクスポートするだけ。
# (後方互換: chozu.core.normalize_keep_kana は従来どおり使える)
normalize_keep_kana = text_normalize.normalize_keep_kana

# 値クリーンアップ(既定の汎用ルール。ドメイン固有の語彙は含めない)
_LIST_SPLIT_RE = re.compile(r"\s*[,、，]\s*")
#: 区切った中の「数字だけ」の部分。1つでもあれば重複を集約しない。
_LIST_NUMBER_RE = re.compile(r"[+\-]?\d+(?:\.\d+)?")

#: cleanup で指定できる汎用ステップ
CLEANUP_STEPS = ("strip", "unwrap_brackets", "dedupe_list")

#: cleanup 未指定時の既定
DEFAULT_CLEANUP = ("strip", "unwrap_brackets", "dedupe_list")

_EXCEL_EPOCH = datetime(1899, 12, 30)  # Excelシリアル値の基準日


def to_text(v) -> str:
    """セル値の文字列化。calamineは整数も 450.0 のfloatで返すため
    '450' に正規化する。

    真偽値は Excel の表示どおり 'TRUE' / 'FALSE' にする(str() だと
    'True' になり、文字列セルの 'TRUE' と見た目が同じでも出力が分かれる)。"""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def is_valid_cell(value: str) -> bool:
    """空欄・None文字列など「値なし」とみなす文字列を弾く。"""
    return value.strip() not in _INVALID_VALUES


def clean_value(value: str, replacements: tuple = (),
                steps: tuple = DEFAULT_CLEANUP) -> str:
    """抽出値の表記クリーンアップ。

    汎用ステップのみを内蔵し、業務ドメイン固有の変換
    (「図番:」の除去など)は TOML の value_replacements で表現する。

    steps:
        "strip"            前後の空白除去
        "unwrap_brackets"  全体を包む括弧を1組だけ除去 "(F0012)" → "F0012"
        "dedupe_list"      カンマ/読点区切りの重複を集約 "A,A" → "A"
                           数字だけの部分があれば何もしない。桁区切り
                           "1,000,000" や寸法 "10,10,5" の同じ数字は、
                           重複ではなく意味のある値なので消してはいけない
    replacements:
        ((コンパイル済み正規表現, 置換後), ...) を順に適用
    """
    s = value
    if "strip" in steps:
        s = s.strip()
    if "unwrap_brackets" in steps:
        if (len(s) >= 2 and s[0] in "(（" and s[-1] in ")）"
                and not any(ch in s[1:-1] for ch in "()（）")):
            s = s[1:-1].strip()
    if "dedupe_list" in steps:
        parts = [p.strip() for p in _LIST_SPLIT_RE.split(s)]
        parts = [p for p in parts if p]
        if (len(parts) > 1
                and not any(_LIST_NUMBER_RE.fullmatch(p) for p in parts)):
            uniq = list(dict.fromkeys(parts))
            if len(uniq) < len(parts):
                s = ",".join(uniq)
    for rx, repl in replacements:
        s = rx.sub(repl, s)
    return s if s else value


#: Excel は数値を有効15桁の10進数として扱う。float の最短表現(repr)を
#: 15桁へ丸めてから使うと、計算結果の端数(8.345000000000001 など)も
#: Excel が表示に使う値(8.345)と揃う。
_EXCEL_DIGITS = Context(prec=15, rounding=ROUND_HALF_EVEN)


def _to_decimal(raw) -> "Optional[Decimal]":
    """セル値を、Excel が表示に使うのと同じ10進数にする。数値でなければ None。"""
    if isinstance(raw, bool):
        return None
    try:
        if isinstance(raw, int):
            return Decimal(raw)
        text = repr(raw) if isinstance(raw, float) else str(raw)
        num = _EXCEL_DIGITS.create_decimal(text.strip())
    except (InvalidOperation, ValueError, TypeError):
        return None
    return num if num.is_finite() else None


def _trailing_commas(part: str) -> int:
    """数値トークン末尾の "," の個数(千単位スケーリングの段数)。"""
    part = part.rstrip()
    return len(part) - len(part.rstrip(","))


def _render_number_token(raw, token: str) -> str:
    """数値プレースホルダ(0 / # / ? / . / , / %)に従って raw を整形する。

    Excel書式のうち、実務の帳票で使う範囲を再現する:
        小数桁    小数点以降の 0/#/? の個数で固定・丸め("0.00" → 8.5→"8.50")
                  丸めは Excel と同じ10進の四捨五入(10.25 → "10.3")
        桁区切り  整数部に "," があれば3桁区切り("#,##0" → 1234567→"1,234,567")
        千単位    末尾の "," 1つにつき1/1000("#,##0," → 1234567→"1,235")
        パーセント "%" があれば100倍して "%" を付す("0%" → 0.85→"85%")
    数値化できない値(文字列など)はそのまま文字列化して返す(防御的)。
    指数・分数・エスケープ等の高度な書式は解釈しない(該当時は素の数値)。
    """
    is_percent = "%" in token

    # 小数点以降のプレースホルダ数 = 小数桁数
    if "." in token:
        frac_part = token.split(".", 1)[1]
        decimals = sum(1 for ch in frac_part if ch in "0#?")
    else:
        decimals = 0

    # "," には2つの意味がある:
    #   桁の間にある "," … 3桁区切り            #,##0   → 1,234,567
    #   桁の後ろに付く "," … 1つにつき1/1000    #,##0,  → 1,235(千単位)
    # 後者を3桁区切りと取り違えると、千円単位の欄が1000倍の値で出る。
    int_part = token.split(".", 1)[0]
    grouping = re.search(r"[0#?]\s*,+\s*[0#?]", int_part) is not None
    scale = _trailing_commas(token)
    if "." in token:
        scale += _trailing_commas(int_part)

    # 整数値で、小数もパーセントも不要なら float を経由しない。
    # float(大きな整数) は 2^53 超で精度が落ちるため(例: ...993→...992)、
    # 整数のまま整形して桁欠けを防ぐ。桁区切りだけは文字列側で付ける。
    if (isinstance(raw, int) and not isinstance(raw, bool)
            and not is_percent and decimals == 0 and scale == 0):
        return f"{raw:,d}" if grouping else str(raw)

    # 丸めは Excel と同じ「10進の四捨五入」で行う。float の書式化
    # (f"{x:.1f}")は2進表現に対する偶数丸めなので、ちょうど半分の値で
    # Excel の表示と食い違う(10.25 を 0.0 で → Excel 10.3 / float 10.2、
    # 2.5 を 0 で → Excel 3 / float 2)。表示文字列を正とする以上、
    # ここがずれると公差や寸法が黙って1目盛り違う値になる。
    num = _to_decimal(raw)
    if num is None:
        return to_text(raw)
    if is_percent:
        num *= 100
    if scale:
        num = num.scaleb(-3 * scale)
    try:
        num = num.quantize(Decimal(1).scaleb(-decimals),
                           rounding=ROUND_HALF_UP)
    except InvalidOperation:          # 桁が大きすぎる等。素の値で返す
        return to_text(raw)

    body = f"{num:,f}" if grouping else f"{num:f}"
    if is_percent:
        body += "%"
    return body


#: 日付・時刻を表す書式トークン。これらを含む書式を MODE_FORMAT で
#: 数値として整形すると、シリアル値に文字を貼り付けた壊れた文字列
#: (例: 41844年月日)になる。値が壊れたことに気づけないため適用しない。
#: 日付を取りたい場合は mode="date" を使う。
_DATE_FMT_RE = re.compile(
    r'ggg|g+e|'                     # 和暦
    r'[yY]{2,}|[mM]{3,}|[dD]{2,}|'  # yyyy / mmm / dd
    r'AM/PM|\[h\]|'                 # 12時間制・経過時間
    r'[hHsS]{1,2}\s*:|:\s*[mMsS]{2}'  # 時刻
)


def is_date_format(fmt: Optional[str]) -> bool:
    """日付・時刻の表示形式か(MODE_FORMAT の適用対象外か)。

    引用リテラルの中身は単なる文字なので判定から除く
    ("yyyy年" の 年 は日付トークンではない)。
    """
    if not fmt:
        return False
    section = fmt.split(";")[0]
    stripped = re.sub(r'"[^"]*"', "", section)
    return _DATE_FMT_RE.search(stripped) is not None


# ---------------------------------------------------------------------------
# 値の申告(警告・件数)
# ---------------------------------------------------------------------------

class ValueNotice(NamedTuple):
    """値の取り出しで、黙って通さず知らせるべきことが起きた記録。

    NG とは別の申告。値が出る場合もあれば(日付でない数値を日付に変換した)、
    値を空にした場合もある(日付として表せない値)。抽出結果(JSON の
    coverage.notices / totals.notices)とトレース(rules[].notices)に残し、
    ログにはルールと種別ごとに1行へまとめて出す。

    kind(機械可読。言語に依存しない):
        date-from-number    mode="date" で、日付の書式が付いていない数値を日付に変換した
        date-serial-1900    そのうちシリアル値が 1〜60(Excel 1900年日付システムでは
                            1日ずれる。60 は実在しない 1900-02-29)
        date-unconvertible  日付として表せない数値(負・巨大・非数)。値は空にした
        date-bool           真偽値(TRUE/FALSE)。値は空にした
        date-time-only      時刻・経過時間の値。日付ではないのでそのまま出した
        format-date         日付・時刻の書式に mode="format"。日付の形で出した
        format-unavailable  表示形式を読めないブック(xls/ods 等)で mode="format"。素の値を出した
    """
    kind: str
    rule: str
    row: int
    col: int
    raw: str        # 元の値(文字列にしたもの)
    output: str     # 出した値。空にした場合は ""
    note: str = ""  # 補足(Excel での表示、書式など)


#: ValueNotice.kind の一覧(表示順)。
NOTICE_KINDS = ("date-from-number", "date-serial-1900", "date-unconvertible",
                "date-bool", "date-time-only", "format-date",
                "format-unavailable", "format-not-applied", "format-partial",
                "range-truncated")


def _notice_message(kind: str, rule: str, count: int) -> str:
    """ログ用の1行。ルールと種別ごとに、件数をまとめて出す。"""
    if kind == "date-from-number":
        return tr("ルール {rule!r}: 日付の書式が付いていない数値を、mode=\"date\" で日付に"
                  "変換しました({count}件)。部品番号や数量など、日付でない値を拾って"
                  "いないか確認してください", rule=rule, count=count)
    if kind == "date-serial-1900":
        return tr("ルール {rule!r}: シリアル値が 1〜60 の数値を日付に変換しました({count}件)。"
                  "Excel の1900年日付システムのブックでは、Excel の表示と1日ずれる"
                  "可能性があります(60 は実在しない 1900-02-29)", rule=rule, count=count)
    if kind == "date-unconvertible":
        return tr("ルール {rule!r}: 日付として表せない数値があったため、値を空にしました"
                  "({count}件)", rule=rule, count=count)
    if kind == "date-bool":
        return tr("ルール {rule!r}: 真偽値(TRUE/FALSE)は日付にできないため、値を空に"
                  "しました({count}件)", rule=rule, count=count)
    if kind == "date-time-only":
        return tr("ルール {rule!r}: 時刻・経過時間の値は日付ではないため、そのまま"
                  "出しました({count}件)", rule=rule, count=count)
    if kind == "format-date":
        return tr("ルール {rule!r}: 日付・時刻の表示形式に mode=\"format\" を使っています"
                  "({count}件)。表示形式は再現せず、2026-04-01 のような日付の形で"
                  "出しました。mode = \"date\" を使ってください", rule=rule, count=count)
    if kind == "format-unavailable":
        return tr("ルール {rule!r}: このブックからは表示形式を読めないため、mode=\"format\" "
                  "の値を書式なしで出しました({count}件)", rule=rule, count=count)
    if kind == "range-truncated":
        return tr("ルール {rule!r}: 終わりの行を数字で決めた range の下に、まだ値の行が続いています"
                  "({count}件)。範囲を広げるか \"F\" を検討してください", rule=rule, count=count)
    if kind == "format-not-applied":
        return tr("ルール {rule!r}: mode=\"format\" で再現できない表示形式(指数・分数・"
                  "条件付き・引用されていない通貨記号など)なので、素の値を出しました"
                  "({count}件)", rule=rule, count=count)
    if kind == "format-partial":
        return tr("ルール {rule!r}: mode=\"format\" の表示形式を一部だけ再現しました"
                  "({count}件)。通貨記号・負の数の括弧などが落ちています", rule=rule,
                  count=count)
    return f"{rule}: {kind} ({count})"


def _log_notices(counts: "dict[tuple[str, str], int]") -> None:
    """(種別, ルール) ごとの件数を、1行ずつログへ出す。"""
    order = {k: i for i, k in enumerate(NOTICE_KINDS)}
    for (kind, rule), n in sorted(counts.items(),
                                  key=lambda kv: (order.get(kv[0][0], 99), kv[0][1])):
        logger.warning(_notice_message(kind, rule, n))


def format_number(raw, fmt: Optional[str]) -> str:
    r"""数値セルの表示形式を再現する(MODE_FORMAT / MODE_FORMAT_ALT)。

    書式内の引用リテラルを位置どおりに並べ、数値部分に値を差し込む。
        値35,      書式 0"mm"       → "35mm"
        値35,      書式 "φ12×"0    → "φ12×35"
        値8.5,     書式 0.00"mm"    → "8.50mm"    (小数桁を再現)
        値1234567, 書式 #,##0"個"   → "1,234,567個" (桁区切りを再現)
        値0.85,    書式 0%          → "85%"        (パーセント)

    リテラルの書き方は2通りあり、どちらも位置どおりに出す:
        "..."   引用符で囲む      書式 0"mm"      → "35mm"
        \x      1文字をエスケープ  書式 0"±"\1     → "590±1"
                                  書式 "φ1.0"\×0.0 → "φ1.0×26.5"
    エスケープを落とすと **公差や記号が黙って消える**(590±1 が 590± に
    なる、φ1.0×26.5 が φ1.026.5 になる)。値が欠けたことに気づけないため、
    必ず出力する。

    数値部分の書式は _render_number_token が解釈する。指数・分数などの
    高度な書式は解釈せず、素の数値を差し込む。
    """
    return format_number_ex(raw, fmt)[0]


def format_number_ex(raw, fmt: Optional[str]) -> "tuple[str, Optional[str]]":
    """format_number と同じ値に、書式の申告の種別を添えて返す。

    申告(数値の値のときだけ):
      format-not-applied  再現できない書式なので素の値を出した(format_plan)
      format-partial      一部だけ再現した。使わずに残った文字に、許可リスト
                          (_FMT_HARMLESS_RE: 色・配置・ロケールだけの指定・空白)
                          以外のものがあった。または、値が負/0 で、それ用の
                          2つ目/3つ目のセクションが書式にあった(正の値の
                          セクションで出したので、括弧や「-」の表示が落ちる)
    """
    numeric = (isinstance(raw, (int, float, Decimal))
               and not isinstance(raw, bool))
    if not fmt:
        return to_text(raw), None
    apply, notice = format_plan(fmt)
    sections = _split_sections(fmt)
    if not apply:
        # 再現対象外(日付書式・解釈できない書式・整数丸めのみ)は素の値。
        # 日付書式のときは呼び出し側(extract_sheet)が format-date で申告する。
        if not numeric:
            return to_text(raw), None
        if notice is None and not is_date_format(fmt) and _sign_section_dropped(raw, sections):
            # 0;-0;"-" のように1つ目が "0" だけでも、負/0 用の表示は落ちる
            notice = "format-partial"
        return to_text(raw), notice
    section = sections[0]  # 正数用の第1セクションのみ使用
    out: list[str] = []
    leftover: list[str] = []
    number_done = False
    # 引用リテラル "..." と エスケープ \x を同じ切り口で拾う
    for token in re.split(r'("[^"]*"|\\.)', section):
        if not token:
            continue
        if len(token) >= 2 and token.startswith('"') and token.endswith('"'):
            out.append(token[1:-1])
        elif len(token) == 2 and token.startswith("\\"):
            out.append(token[1])          # \× → ×、\1 → 1
        elif not number_done and re.search(r"[0#?]", token):
            out.append(_render_number_token(raw, _FMT_HARMLESS_RE.sub("", token)))
            number_done = True
            leftover.append(re.sub(r"[0#?.,%]", "", token))
        else:
            leftover.append(token)        # 2つ目の数値トークンも含め、使わない
    text = (to_text(raw) + "".join(out)) if not number_done else "".join(out)
    if not numeric:
        return text, None
    rest = _FMT_HARMLESS_RE.sub("", "".join(leftover))
    partial = bool(rest.strip()) or _sign_section_dropped(raw, sections)
    return text, ("format-partial" if partial else None)


def _sign_section_dropped(raw, sections: list) -> bool:
    """値が負で2つ目のセクション、または0で3つ目のセクションがあるか。

    chozu は正の値用の1つ目のセクションしか使わないので、そのとき
    負の数の括弧や、0 を「-」と見せる指定が落ちる。
    """
    try:
        v = float(raw)
    except (TypeError, ValueError):
        return False
    return (v < 0 and len(sections) >= 2) or (v == 0 and len(sections) >= 3)


# ---------------------------------------------------------------------------
# 設定(プロファイル)
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class Condition:
    """条件付き必須(conditional required)の条件定義。

    [<プロファイル>.when.<名前>] テーブルで定義し、ルールの required から
    名前で参照する。

        [SPEC.when.kind_a]
        rule = "kind"          # このルールの採用値が
        equals = "a"           # "a" のとき条件成立(このとき必須になる)

    比較は以下のいずれか1つ(排他):
        equals   完全一致
        in       いずれかに一致(配列)
        matches  正規表現に前方一致
    条件の参照先ルールが値を取れなかった場合、条件は不成立(=必須でない)
    として扱う ―― 区分自体が読めない状況で、区分依存の項目を必須と
    判定しても意味がないため。

    **合成条件**: 上の「自前の比較」の代わりに、他の条件を組み合わせて
    定義できる(AND/OR/NOT が書ける)。

        [SPEC.when.needs_base]
        all_of  = ["kind_a"]      # 全て成立
        none_of = ["special"]     # どれも成立しない(否定)
        any_of  = ["x", "y"]      # どれか成立

    自前の比較と合成の混在は禁止(結合方法が設定から読み取れなくなり、
    プレビューの「引き金と採用値」も1つに定まらなくなるため)。混ぜたい
    ときは部品に名前を付けて分ける。合成条件どうしは入れ子にできるが、
    循環参照は読み込み時にエラーになる。
    """

    name: str
    rule: str = ""                  # 参照先ルールの name(合成条件では空)
    equals: Optional[str] = None
    in_: tuple = ()
    matches: Optional[re.Pattern] = None
    all_of: tuple = ()              # 合成: 全て成立
    any_of: tuple = ()              # 合成: どれか成立
    none_of: tuple = ()             # 合成: どれも成立しない

    @property
    def is_composite(self) -> bool:
        return bool(self.all_of or self.any_of or self.none_of)

    def holds(self, value: Optional[str]) -> bool:
        """参照先ルールの採用値 value に対して条件が成立するか。

        合成条件は値ではなく他の条件の結果で決まるので、こちらでは扱わない
        (holds_composite を使う)。
        """
        if self.is_composite:
            raise ValueError(
                tr("合成条件 {name!r} は holds_composite で評価します", name=self.name))
        if value is None:
            return False            # 参照先が非検出 → 条件不成立
        if self.equals is not None:
            return value == self.equals
        if self.in_:
            return value in self.in_
        if self.matches is not None:
            return self.matches.match(value) is not None
        return False

    def holds_composite(self, results: dict) -> bool:
        """合成条件を、既に判定済みの他条件の結果から評価する。

        results: 条件名 → 成立したか。評価順は依存の浅い順に並べてあるので
        (load_profile が確定させる)、参照先は必ず先に入っている。
        all_of と none_of を併記した場合は AND(全て満たし、かつどれも
        該当しない)。any_of を混ぜる場合も同じく AND で結合する。
        """
        if self.all_of and not all(results.get(n, False) for n in self.all_of):
            return False
        if self.any_of and not any(results.get(n, False) for n in self.any_of):
            return False
        if self.none_of and any(results.get(n, False) for n in self.none_of):
            return False
        return True


#: 合成条件のキー。all_of/any_of は AND/OR、none_of は否定(NOT)。
COMPOSE_KEYS = ("all_of", "any_of", "none_of")

#: 合成条件の入れ子の深さがこれを超えたら警告する。
#: エラーにはしない ―― 動作としては有限で正しいが、これ以上深いと
#: 人間が設定を追えなくなるため(部品に名前を付けて分けるのが本筋)。
MAX_CONDITION_DEPTH = 5


def _resolve_condition_order(conditions: "dict[str, Condition]",
                             profile: str) -> "list[str]":
    """合成条件の参照を検証し、評価順(依存の浅い順)を返す。

    ここでやること:
      1. 参照先が実在するか(タイプミス検出)
      2. 循環参照の検出 ―― a→b→a のような設定は無限再帰になるため、
         実行時ではなく読み込み時に経路付きで弾く
      3. 依存の浅い順に並べる ―― 評価時は前から見るだけで済み、
         再帰呼び出しをしないのでスタックを消費しない

    深すぎる入れ子は警告するが、エラーにはしない。
    """
    order: list[str] = []
    state: dict[str, int] = {}      # 0=未訪問 1=訪問中 2=確定
    depth_of: dict[str, int] = {}

    def visit(name: str, path: list) -> int:
        """name を確定させ、その入れ子の深さを返す。"""
        st = state.get(name, 0)
        if st == 1:                                  # 訪問中に再訪 = 循環
            cycle = path[path.index(name):] + [name]
            raise ProfileError(
                tr("[{profile}.when.{name}]: 条件の参照が循環しています: ",
                   profile=profile,
                   name=name)
                + " → ".join(cycle))
        if st == 2:
            return depth_of[name]

        state[name] = 1
        cond = conditions[name]
        deepest = 0
        for key in COMPOSE_KEYS:
            for ref in getattr(cond, key):
                if ref not in conditions:
                    raise ProfileError(
                        tr(("[{profile}.when.{name}] {key}:"
                            " 条件 {ref!r} がありません(定義済み: {v})"),
                           profile=profile,
                           name=name,
                           key=key,
                           ref=ref,
                           v=', '.join(sorted(conditions)) or tr("なし")))
                deepest = max(deepest, visit(ref, path + [name]) + 1)
        state[name] = 2
        depth_of[name] = deepest
        order.append(name)
        return deepest

    for name in sorted(conditions):
        visit(name, [])

    for name, d in sorted(depth_of.items()):
        if d > MAX_CONDITION_DEPTH:
            logger.warning(
                tr(("[{0}.when.{1}]: 条件の入れ子が {2} 段あります(推奨は "
                    "{3} 段まで)。部品に名前を付けて分けると読みやすくなります。"), profile, name, d, MAX_CONDITION_DEPTH))
    return order


@dataclass(frozen=True)
class Rule:
    """rules の1行 = 1つの抽出ルール。

    v3では「何番目の一致を採るか(occurrence)」と「必須かどうか
    (required)」を独立させた。v2の occurrence は両者を1つの整数に
    押し込んでいたため(0=任意、n=n番目かつ必須、負数は|n|と同義)、
    直交する概念が混ざっていた。v2形式は読み込み時に自動変換される。
    """

    pattern: str        # ランドマーク検索の正規表現(元文字列)
    regex: re.Pattern   # コンパイル済み
    mode: int           # MODE_*
    offsets: tuple      # ランドマークからの相対位置
    name: str           # 出力項目名
    occurrence: int     # 1以上。n番目に一致したランドマークを採用
    required: bool | str
    column: str = ""    # 出力列名(空なら name を使う。v4のcolumnキー用)
        # True/False: 常に必須 / 常に任意
        # 文字列: 条件名([<プロファイル>.when.<名前>] を参照)。
        #   条件が成立したときだけ必須になる(条件付き必須)。
        #   判定はシート内の全ルール評価後に行う ―― 参照先ルールが
        #   後のセクションにあってもよい。
    allow_empty: bool = False   # True: ランドマークが一致しても値セルが
        #   空なら、NG2/NG12 を立てず空欄を許容する(見出しは存在するが
        #   記入されないことが正常にありうる項目向け)。ランドマーク自体が
        #   見つからない場合(NG1/NG11)は従来どおり報告する ―― allow_empty
        #   が緩めるのは「検出した先が空」のケースだけ。
    output: bool = True         # False: CSVに列を作らない「消化専用」ルール。
        #   ランドマークと値のセルは通常どおり「使用済み」になるため、
        #   UNUSED(余りセル)として報告されなくなる。帳票に在るが取り込む
        #   必要のない欄(承認印・定型注記など)のノイズ抑制に使う。
        #   列を作らないのは **全シート共通の静的な決定** なので、
        #   「1ルール=1列」の矩形性は崩れない(その列が最初から無いだけ)。

    @property
    def column_name(self) -> str:
        """CSVの列見出し(column 指定があればそれ、無ければ name)。"""
        return self.column or self.name

    @property
    def conditional(self) -> Optional[str]:
        """条件付き必須なら条件名、そうでなければ None。"""
        return self.required if isinstance(self.required, str) else None


@dataclass
class Profile:
    """1つの帳票様式(プロファイル)の定義。"""

    name: str
    section_names: list[str]                  # output_columns の大項目名
    header_rows: tuple[list[str], list[str]]  # (大項目名の行, 列名の行)。CSVに書くのは列名の行だけ(全項目版)
    header_to_section: dict[str, int]         # 見出し文字列 → セクション番号
    max_section: int
    rules: list[list[Rule]]                   # セクションごとのルール群
    ignore_words: list[set[str]]
    skip_sheets: frozenset[str]
    value_replacements: tuple                 # ((compiled regex, repl), ...)
    cleanup_steps: tuple = DEFAULT_CLEANUP    # 適用する汎用クリーンアップ
    text_normalize: str = text_normalize.DEFAULT_STRATEGY
        # セル値の正規化戦略("ja"/"nfkc"/"casefold"/"none"、独自登録も可)。
        # 帳票の言語に対応するもので、UIの表示言語とは無関係。
    uses_format_mode: bool = False            # MODE_FORMAT系ルールの有無
    conditions: dict = field(default_factory=dict)
        # 条件名 → Condition。ルールの required から名前で参照される。
    provenance: dict = field(default_factory=dict)
        # id(Rule) -> 由来("rule_groups.共通概要" / プロファイル名)。
        # check --resolve での展開表示に使用。
    stamp: "Optional[ConfigStamp]" = None
        # 読み込んだ設定TOMLの素性(パス・更新日時・内容ハッシュ)。
        # 出力に刻んで「設定の取り違え/未保存」を検知するために持ち回る。
    cond_order: tuple = ()
        # 条件の評価順(依存の浅い順)。合成条件を再帰なしで評価するため、
        # load_profile が循環検出と同時に確定させる。
    scan_missing_sections: bool = False
        # True: 見出しが見つからないセクションのルールを、見出しが確定して
        # いない範囲に対して評価する(表記ゆれで区画が取れなかった場合の救済)。
    header_match: str = "exact"
        # section_headers の照合方法(HEADER_MATCH_MODES)。header_to_section の
        # キーもこの方法で作ってあるので、引くときは header_key() を通す。
    max_row: Optional[int] = None
    max_col: Optional[int] = None
        # 読み取る範囲の上限(1始まり。None = 上限なし = 従来どおり)。
        # これより下の行・右の列は読まない(抽出にも UNUSED にも出ない)。

    @property
    def read_limits(self) -> dict:
        """WorkbookReader に渡す読み取り範囲の上限。"""
        return {"max_row": self.max_row, "max_col": self.max_col}

    @property
    def normalizer(self) -> Callable[[str], str]:
        """このプロファイルのセル値正規化関数。"""
        return text_normalize.get(self.text_normalize)


#: プロファイル内で有効なキー(チェッカで未知キー検出に使用)
KNOWN_PROFILE_KEYS = frozenset({
    "section_headers", "output_columns", "rules", "ignore_words",
    "skip_sheets",
    "include", "value_replacements", "cleanup", "text_normalize",
    "when", "scan_missing_sections", "max_row", "max_col", "header_match",
})

#: section_headers の照合方法(プロファイルの header_match)。
#:   exact         正規化した文字の前後の空白だけを除いて、完全一致で比べる(既定)
#:   ignore_space  さらに途中の空白類(半角・全角の空白、タブ、セル内改行)を
#:                 すべて消してから比べる。「1. 寸 法」も「1.寸法」になる
HEADER_MATCH_MODES = ("exact", "ignore_space")
_SPACES_RE = re.compile(r"\s+")


def header_key(text: str, mode: str = "exact") -> str:
    """見出しの照合に使う文字列(正規化済みのセル値から作る)。"""
    s = str(text).strip()
    if mode == "ignore_space":
        s = _SPACES_RE.sub("", s)
    return s

#: Excel の上限(行数・列数)。max_row / max_col はこれを超えられない
EXCEL_MAX_ROW = 1_048_576
EXCEL_MAX_COL = 16_384


def _limit_col(s: str) -> Optional[int]:
    """列記号 → 列番号("A" → 1、"AZ" → 52、小文字も可)。列記号でなければ None。"""
    if not isinstance(s, str) or not re.fullmatch(r"[A-Za-z]{1,3}", s):
        return None
    n = 0
    for ch in s.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def _read_limit(params: dict, profile: str, key: str) -> Optional[int]:
    """読み取る範囲の上限。品種(プロファイル)に書いてあればそれ、無ければ [ini] の値
    (全品種の既定)、どちらにも無ければ None(上限なし)。"""
    for table in (params.get(profile), params.get("ini")):
        if isinstance(table, dict) and key in table:
            return read_limit_value(key, table[key])
    return None


def read_limit_value(key: str, v) -> Optional[int]:
    """max_row / max_col の値を数に直す。不正なら None。
    max_row は正の整数、max_col は正の整数か列記号("AZ")。"""
    if key == "max_col" and isinstance(v, str):
        n = _limit_col(v)
    elif _is_int(v):
        n = v
    else:
        return None
    top = EXCEL_MAX_ROW if key == "max_row" else EXCEL_MAX_COL
    return n if n is not None and 1 <= n <= top else None


def read_schema_version(params: dict) -> Optional[int]:
    """[ini] / [meta] テーブルから schema_version を取得。無ければ None。"""
    # 見る順番を固定する。RESERVED_TABLES(frozenset)を回すと走査順が
    # 実行ごとに変わり、[rule_groups] を先に引いて「無し」と誤判定する
    # ことがあった(= 同じ設定で結果が変わる)。版を持つのは ini / meta だけ。
    for t in ("ini", "meta"):
        table = params.get(t)
        if isinstance(table, dict) and "schema_version" in table:
            return table["schema_version"]
    return None


def read_toml(toml_path: str | Path) -> dict:
    """設定TOMLを読む共通の入口。読めない理由は ProfileError で伝える。

    - 先頭のBOMは外す。Windowsのメモ帳で「UTF-8(BOM付き)」として保存した
      設定は、TOMLの仕様上は構文エラーになるが、利用者には見分けられない。
    - UTF-8 以外(Shift_JIS・UTF-16)は、何で保存し直せばよいかを伝える。
    """
    toml_path = Path(toml_path)
    try:
        data = toml_path.read_bytes()
    except FileNotFoundError:
        # 既定名のまま実行したときにトレースバックを見せない ―― 次に何を
        # すればよいか(指定するか雛形を作るか)を示す。
        raise ProfileError(
            tr(("設定ファイルが見つかりません: {toml_path}\n"
                "--toml で設定ファイルを指定するか、chozu init "
                "で雛形を作成してください。"),
               toml_path=toml_path)) from None
    except OSError as e:
        raise ProfileError(
            tr("設定ファイルを読めません: {toml_path} ({e})", toml_path=toml_path, e=e)) from None
    if data.startswith(b"\xef\xbb\xbf"):
        data = data[3:]
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        raise ProfileError(
            tr(("{name}: UTF-8 で保存されていません(Shift_JIS "
                "や UTF-16 は読めません)。エディタの保存時に UTF-8 "
                "を選んで保存し直してください"),
               name=toml_path.name)) from None
    try:
        return tomllib.loads(text)
    except tomllib.TOMLDecodeError as e:
        raise ProfileError(tr("{name}: TOML構文エラー: {e}", name=toml_path.name, e=e)) from None


def list_profiles(toml_path: str | Path) -> list[str]:
    """TOML内のプロファイル名一覧([ini]/[meta] を除く)。"""
    params = read_toml(toml_path)
    return [k for k in params if k not in RESERVED_TABLES]


# ---------------------------------------------------------------------------
# 設定の「型」の検証
# ---------------------------------------------------------------------------
# TOMLとしては正しいが型が違う書き方(skip_sheets = "表紙"、at = [0, 1.5]、
# equals = 1 など)は、以前は内部の TypeError でトレースバックになるか、
# もっと悪いことに黙って別の意味で動いていた:
#   skip_sheets = "表紙"            → 「表」「紙」という名前のシートを除外
#   value_replacements = ["ab"]     → "a" を "b" に置換
#   in = "ab"                       → 値が "a" でも "b" でも "ab" でも成立
#   equals = 1                      → 値 "1" と決して一致しない
# 読み込み時に型を確かめ、どこをどう直すかを伝える。

#: セクション番号の上限。rules のグループ数や行範囲の表をこの長さで確保する
#: ので、桁を間違えた番号(100000000)でメモリを使い果たさないようにする。
MAX_SECTION_INDEX = 999
#: at(オフセット)の絶対値の上限 = Excelの最大行数。
MAX_OFFSET = 1_048_576


def _is_int(v) -> bool:
    return isinstance(v, int) and not isinstance(v, bool)


def _is_scalar_text(v) -> bool:
    """文字列、または文字列として読める数値(真偽値・配列・テーブルは不可)。"""
    return isinstance(v, str) or (isinstance(v, (int, float))
                                  and not isinstance(v, bool))


def _rule_shape_problems(row, where: str) -> list[str]:
    out: list[str] = []
    if not isinstance(row, dict):
        return []       # _parse_rule が形式の説明つきで報告する
    def want_str(key, allow_empty=True):
        if key in row and not isinstance(row[key], str):
            out.append(tr("{where}: {key} は文字列です: {v!r}",
                          where=where,
                          key=key,
                          v=row[key]))
        elif key in row and not allow_empty and not row[key].strip():
            out.append(tr("{where}: {key} が空です", where=where, key=key))
    want_str("mark")
    want_str("name", allow_empty=False)
    want_str("column")
    want_str("sep")
    want_str("mode")
    if "occ" in row and not _is_int(row["occ"]):
        out.append(tr("{where}: occ は 0 以外の整数です: {v!r}", where=where, v=row['occ']))
    req = row.get("required")
    if isinstance(req, str) and not req.strip():
        out.append(tr("{where}: required の条件名が空です", where=where))
    at = row.get("at")
    if "at" in row:
        is_range = row.get("mode") == "range"
        if not isinstance(at, (list, tuple)):
            out.append(tr(("{where}: at は配列です(例: at = [0, "
                           "1]): {at!r}"),
                          where=where,
                          at=at))
        elif is_range and len(at) < 4:
            out.append(
                tr(("{where}: mode = \"range\" の at は4要素です(開始行, "
                    "開始列, 終了行, 終了列 の差分): {v!r}"),
                   where=where,
                   v=list(at)))
        elif len(at) < 2:
            out.append(tr("{where}: at は [行の差分, 列の差分] の2要素です: {v!r}",
                          where=where,
                          v=list(at)))
        else:
            for i, v in enumerate(at[:4]):
                if v == "F" and isinstance(v, str):
                    if not is_range:
                        out.append(
                            tr(("{where}: at の \"F\" は mode = \"range\" "
                                "でだけ使えます: {v!r}"),
                               where=where,
                               v=list(at)))
                        break
                    continue
                if not _is_int(v):
                    out.append(
                        tr("{where}: at の要素は整数です", where=where)
                        + (tr("(範囲の終端には \"F\" も可)") if is_range else "")
                        + f": {v!r}")
                    break
                if abs(v) > MAX_OFFSET:
                    out.append(
                        tr(("{where}: at の値が大きすぎます(±{MAX_OFFSET:,} "
                            "まで): {v!r}"),
                           where=where,
                           MAX_OFFSET=MAX_OFFSET,
                           v=v))
                    break
    return out


def _rules_shape_problems(rules, where: str) -> list[str]:
    if not isinstance(rules, (list, tuple)):
        return [tr(("{where} は「セクションごとのルールの配列」の配列です(例:"
                    " rules = [[ {{ mark = ..., at = [0, 1], name = ... }} "
                    "]]): {rules!r:.80}"),
                   where=where,
                   rules=rules)]
    out: list[str] = []
    for gi, group in enumerate(rules):
        if not isinstance(group, (list, tuple)):
            out.append(tr("{where}[{gi}] はルールの配列です: {group!r:.80}",
                          where=where,
                          gi=gi,
                          group=group))
            continue
        for ri, row in enumerate(group):
            out.extend(_rule_shape_problems(row, f"{where}[{gi}][{ri}]"))
    return out


def _shape_problems(params: dict, profile: str) -> list[str]:
    """設定の型の誤りを、直し方が分かる文で返す(無ければ空)。"""
    out: list[str] = []
    p = params.get(profile)
    if not isinstance(p, dict):
        return [tr(("[{profile}] はテーブルではありません([{profile}] "
                    "の下にキーを書きます)"),
                   profile=profile)]
    w = f"[{profile}]"

    def str_list(key, what=None):
        what = what or tr("文字列")
        v = p.get(key)
        if v is None:
            return
        if not isinstance(v, (list, tuple)):
            out.append(tr(("{w} {key} は配列です(例: {key} = [\"...\"])"
                           ": {v!r:.80}"),
                          w=w,
                          key=key,
                          v=v))
            return
        for x in v:
            if not isinstance(x, str):
                out.append(tr(("{w} {key} の要素は{what}です(数値も引用符で囲みます)"
                               ": {x!r:.80}"),
                              w=w,
                              key=key,
                              what=what,
                              x=x))
                return

    sh = p.get("section_headers")
    if sh is not None:
        if not isinstance(sh, (list, tuple)):
            out.append(tr(("{w} section_headers は [[\"見出し\", "
                           "番号], ...] の形です: {sh!r:.80}"),
                          w=w,
                          sh=sh))
        else:
            for row in sh:
                if (not isinstance(row, (list, tuple)) or len(row) != 2
                        or not _is_scalar_text(row[0])
                        or not _is_int(row[1])):
                    out.append(tr(("{w} section_headers の行は [\"見出し\", "
                                   "番号] の形です: {row!r:.80}"),
                                  w=w,
                                  row=row))
                elif not 1 <= row[1] <= MAX_SECTION_INDEX:
                    out.append(
                        tr(("{w} section_headers の番号は 1〜{MAX_SECTION_INDEX} "
                            "です(0 は見出しより前の部分で、書けません): {row!r}"),
                           w=w,
                           MAX_SECTION_INDEX=MAX_SECTION_INDEX,
                           row=row))
    if "rules" in p:
        out.extend(_rules_shape_problems(p["rules"], f"{w} rules"))

    iw = p.get("ignore_words")
    if iw is not None:
        if not isinstance(iw, (list, tuple)) or any(
                not isinstance(g, (list, tuple))
                or any(not _is_scalar_text(x) for x in g) for g in iw):
            out.append(tr(("{w} ignore_words は セクションごとの語の配列です(例:"
                           " ignore_words = [[\"以上\"], []]):"
                           " {iw!r:.80}"),
                          w=w,
                          iw=iw))
    str_list("skip_sheets", tr("シート名(文字列)"))
    str_list("cleanup")
    str_list("include", tr("部品名(文字列)"))
    vr = p.get("value_replacements")
    if vr is not None:
        if not isinstance(vr, (list, tuple)) or any(
                not isinstance(r, (list, tuple)) or len(r) != 2
                or not all(isinstance(x, str) for x in r) for r in vr):
            out.append(tr(("{w} value_replacements は [[\"正規表現\", "
                           "\"置換後\"], ...] の形です: {vr!r:.80}"),
                          w=w,
                          vr=vr))
    if "text_normalize" in p and not isinstance(p["text_normalize"], str):
        out.append(tr("{w} text_normalize は文字列です: {v!r}", w=w, v=p['text_normalize']))
    ini = params.get("ini") if isinstance(params.get("ini"), dict) else {}
    for where, table in (("[ini]", ini), (w, p)):
        examples = (("max_row", "max_row = 200"),
                    ("max_col", tr('max_col = "AZ" または max_col = 52')))
        for key, eg in examples:
            if key in table and read_limit_value(key, table[key]) is None:
                top = (f"{EXCEL_MAX_ROW:,}" if key == "max_row"
                       else f"{EXCEL_MAX_COL:,}(XFD)")
                out.append(tr(("{where} {key} は 1〜{top} の整数{v}です(例:"
                               " {eg}): {v2!r:.80}"),
                              where=where,
                              key=key,
                              top=top,
                              v=tr("か列記号") if key == 'max_col' else '',
                              eg=eg,
                              v2=table[key]))
    if "header_match" in p and p["header_match"] not in HEADER_MATCH_MODES:
        out.append(tr("{w} header_match は {v} のどれかです: {v2!r:.80}",
                      w=w, v=" / ".join(f'"{m}"' for m in HEADER_MATCH_MODES),
                      v2=p["header_match"]))
    if ("scan_missing_sections" in p
            and not isinstance(p["scan_missing_sections"], bool)):
        out.append(tr(("{w} scan_missing_sections は true "
                       "/ false です: {v!r:.80}"),
                      w=w,
                      v=p['scan_missing_sections']))
    oc = p.get("output_columns")
    if oc is not None:
        if not isinstance(oc, (list, tuple)) or any(
                not isinstance(r, (list, tuple)) or len(r) != 2
                or not isinstance(r[0], str)
                or not isinstance(r[1], (list, tuple))
                or any(not isinstance(c, str) for c in r[1]) for r in oc):
            out.append(tr(("{w} output_columns は [[\"区分名\", "
                           "[\"列名\", ...]], ...] の形です: {oc!r:.80}"),
                          w=w,
                          oc=oc))

    when = p.get("when")
    if when is not None:
        if not isinstance(when, dict):
            out.append(tr(("{w} when はテーブルです([{profile}.when.<条件名>] "
                           "と書きます): {when!r:.80}"),
                          w=w,
                          profile=profile,
                          when=when))
        else:
            for cname, ct in when.items():
                cw = f"[{profile}.when.{cname}]"
                if not isinstance(ct, dict):
                    out.append(tr("{cw} はテーブルです: {ct!r:.80}", cw=cw, ct=ct))
                    continue
                if "rule" in ct and not isinstance(ct["rule"], str):
                    out.append(tr("{cw} rule はルールの name(文字列)です: {v!r:.80}",
                                  cw=cw,
                                  v=ct['rule']))
                if "equals" in ct and not isinstance(ct["equals"], str):
                    out.append(
                        tr(("{cw} equals は文字列です(セルの値は文字列として比べるので、"
                            "数値も引用符で囲みます): {v!r:.80}"),
                           cw=cw,
                           v=ct['equals']))
                if "matches" in ct and not isinstance(ct["matches"], str):
                    out.append(tr("{cw} matches は正規表現(文字列)です: {v!r:.80}",
                                  cw=cw,
                                  v=ct['matches']))
                if "in" in ct and (
                        not isinstance(ct["in"], (list, tuple))
                        or any(not isinstance(x, str) for x in ct["in"])):
                    out.append(tr(("{cw} in は文字列の配列です(例: in = [\"a\", "
                                   "\"b\"]): {v!r:.80}"),
                                  cw=cw,
                                  v=ct['in']))
                for key in COMPOSE_KEYS:
                    if key in ct and (
                            not isinstance(ct[key], (list, tuple))
                            or any(not isinstance(x, str) for x in ct[key])):
                        out.append(tr("{cw} {key} は条件名(文字列)の配列です: {v!r:.80}",
                                      cw=cw,
                                      key=key,
                                      v=ct[key]))

    groups = params.get("rule_groups")
    if groups is not None:
        if not isinstance(groups, dict):
            out.append(tr(("[rule_groups] はテーブルです([rule_groups.<部品名>] "
                           "と書きます)")))
        else:
            for gname, g in groups.items():
                gw = f"[rule_groups.{gname}]"
                if not isinstance(g, dict):
                    out.append(tr("{gw} はテーブルです: {g!r:.80}", gw=gw, g=g))
                elif "rules" in g:
                    out.extend(_rules_shape_problems(g["rules"],
                                                     f"{gw} rules"))
    return out


_V4_KEYS = {"mark", "at", "name", "mode", "occ", "required", "column", "sep",
            "allow_empty", "output"}


def _rule_from_fields(pattern, mode, offsets, name, occ, required, column,
                      where: str, allow_empty=False, output=True) -> Rule:
    """検証済みでない生の値から Rule を組み立てる(v3/v4共通の後段)。"""
    if isinstance(required, bool):
        req: bool | str = required
    elif isinstance(required, str):
        req = required              # 条件名(load_profile で存在を検証)
    else:
        raise ProfileError(
            tr(("{where}: required は true/false "
                "か条件名(文字列)です: {required!r}"),
               where=where,
               required=required))
    if not isinstance(allow_empty, bool):
        raise ProfileError(
            tr(("{where}: allow_empty は true/false "
                "です: {allow_empty!r}"),
               where=where,
               allow_empty=allow_empty))
    if not isinstance(output, bool):
        raise ProfileError(
            tr(("{where}: output は true/false です:"
                " {output!r}"),
               where=where,
               output=output))
    if occ == 0:
        raise ProfileError(
            tr(("{where}: occ に 0 は使えません(正=先頭から何番目, "
                "負=末尾から何番目)"),
               where=where))
    try:
        regex = re.compile(pattern)
    except re.error as e:
        raise ProfileError(tr("{where}: 正規表現エラー {pattern!r}: {e}",
                              where=where,
                              pattern=pattern,
                              e=e)) from e
    if mode not in _VALID_MODES:
        raise ProfileError(tr("{where}: 未知の検出モード {mode!r} ({pattern!r})",
                              where=where,
                              mode=mode,
                              pattern=pattern))
    if not isinstance(offsets, (list, tuple)) or len(offsets) < 2:
        raise ProfileError(tr("{where}: オフセットが不正です: {offsets!r}",
                              where=where,
                              offsets=offsets))
    return Rule(pattern, regex, int(mode), tuple(offsets), str(name),
                occ, req, str(column), bool(allow_empty), bool(output))


def _parse_rule_v4(spec: dict, where: str) -> Rule:
    """v4のインラインテーブル形式をパースする。

        { mark = "幅", at = [0, 2], name = "width" }
        { mark = "径", at = [0, 2], name = "dia", mode = "format" }
        { mark = "備考", at = [0, 1], name = "remark", required = false }
        { mark = "改訂", at = [0, 1], name = "rev", allow_empty = true }

        { mark = "承認", at = [0, 1], name = "approval", output = false }

    既定: mode="text", occ=1, required=true, column=name, allow_empty=false,
    output=true。output=false のときだけ required の既定が false になる
    (消化が目的で、拾えないこと自体は問題ではないため)。
    範囲モード(mode="range")の区切り文字は sep キー(TOMLの1行制約を
    避けるため offsets には入れない)。
    allow_empty=true のとき、ランドマークは一致したが値セルが空でも
    NG2/NG12 を立てず空欄を許容する(ランドマーク自体の欠落=NG1/NG11 は
    従来どおり)。
    output=false のとき、CSVに列を作らずに該当セルだけを「使用済み」に
    する(UNUSED のノイズ抑制)。列が無いのは全シート共通なので矩形性は
    保たれる。
    """
    shape = _rule_shape_problems(spec, where)
    if shape:
        raise ProfileError(shape[0])
    unknown = set(spec) - _V4_KEYS
    if unknown:
        raise ProfileError(
            tr("{where}: 未知のキー {v} (使えるのは: {v2})",
               where=where,
               v=sorted(unknown),
               v2=', '.join(sorted(_V4_KEYS))))
    if "mark" not in spec:
        raise ProfileError(tr("{where}: mark(ランドマーク)は必須です", where=where))
    if "at" not in spec:
        raise ProfileError(tr("{where}: at(オフセット)は必須です", where=where))
    if "name" not in spec:
        raise ProfileError(tr("{where}: name(項目名)は必須です", where=where))

    mode_raw = spec.get("mode", "text")
    if mode_raw not in MODE_NAMES:
        raise ProfileError(
            tr(("{where}: 未知のモード {mode_raw!r} (使えるのは:"
                " {v})"),
               where=where,
               mode_raw=mode_raw,
               v=', '.join(MODE_NAMES)))
    mode = MODE_NAMES[mode_raw]

    offsets = list(spec["at"])
    if "sep" in spec:               # 範囲モードの区切りを offsets 末尾へ復元
        offsets = offsets + [spec["sep"]]

    output = spec.get("output", True)
    # 消化専用ルール(output=false)は「拾うこと」自体が目的ではなく
    # 「余りセルを消す」ためのものなので、required の既定を false にする。
    # 存在を保証したい場合は required = true と明示すればよい。
    default_required = True if output else False
    return _rule_from_fields(
        pattern=spec["mark"], mode=mode, offsets=offsets, name=spec["name"],
        occ=int(spec.get("occ", 1)),
        required=spec.get("required", default_required),
        column=spec.get("column", ""), where=where,
        allow_empty=spec.get("allow_empty", False), output=output)


def _parse_rule(row, where: str) -> Rule:
    """rules の1行(v4インラインテーブル形式)をパースする。

        { mark = "幅", at = [0, 2], name = "width" }
    """
    if not isinstance(row, dict):
        raise ProfileError(
            tr(("{where}: ルールはインラインテーブル形式です {{{{ mark, at, name }}}}:"
                " "),
               where=where) + repr(row))
    return _parse_rule_v4(row, where)


def load_profile(toml_path: str | Path, profile: str) -> Profile:
    """TOMLを読み込み、指定プロファイルの設定を検証付きで返す。"""
    toml_path = Path(toml_path)
    params = read_toml(toml_path)
    try:
        return _load_profile(toml_path, params, profile)
    except ChozuError:
        raise
    except (TypeError, ValueError, KeyError, IndexError, AttributeError,
            OverflowError, re.error) as e:
        # 型の検証をすり抜けた想定外の形。内部の例外をそのまま見せても
        # 直し方が分からないので、設定の誤りとして報告する。
        raise ProfileError(
            tr(("[{profile}] 設定の形が正しくありません({v}:"
                " {e})。chozu check で確認するか、docs/USER_GUIDE.md "
                "の書式と見比べてください"),
               profile=profile,
               v=type(e).__name__,
               e=e)) from e


def _load_profile(toml_path: Path, params: dict, profile: str) -> Profile:
    ver = read_schema_version(params)
    if ver is not None and (isinstance(ver, bool)
                            or not isinstance(ver, (int, float))):
        raise ProfileError(
            tr(("{name}: [ini] schema_version は整数で書きます(schema_version "
                "= {SUPPORTED_SCHEMA})。現在: {ver!r}"),
               name=toml_path.name,
               SUPPORTED_SCHEMA=SUPPORTED_SCHEMA,
               ver=ver))
    if ver is None:
        logger.warning(tr(("{0}: [ini] schema_version がありません(v{1} "
                           "とみなします)"), toml_path.name, SUPPORTED_SCHEMA))
    elif ver != SUPPORTED_SCHEMA:
        raise ProfileError(
            tr(("{name}: schema_version {ver} は未対応です(対応:"
                " {SUPPORTED_SCHEMA})。設定を v{SUPPORTED_SCHEMA} "
                "形式(インラインテーブル)へ更新してください。"),
               name=toml_path.name,
               ver=ver,
               SUPPORTED_SCHEMA=SUPPORTED_SCHEMA))

    if profile in RESERVED_TABLES:
        raise ProfileError(tr("{profile!r} は設定用テーブルでありプロファイルとして読み出しできません",
                              profile=profile))
    if profile not in params:
        raise ProfileError(
            tr(("プロファイル {profile!r} が {name} にありません "
                "(定義済み: {v})"),
               profile=profile,
               name=toml_path.name,
               v=', '.join(list_profiles(toml_path))))
    problems = _shape_problems(params, profile)
    if problems:
        more = (tr("\n(ほか {n} 件)", n=len(problems) - 5)
                if len(problems) > 5 else "")
        raise ProfileError("\n".join(problems[:5]) + more)
    p = params[profile]

    output_columns = p.get("output_columns")   # v4では省略可(rulesから生成)
    section_headers = p.get("section_headers")
    rules_src = p.get("rules")
    if section_headers is None or rules_src is None:
        raise ProfileError(
            tr(("[{profile}] section_headers / "
                "rules は必須です"),
               profile=profile))
    ignore_words = p.get("ignore_words", [])
    skip_sheets = frozenset(p.get("skip_sheets", []))

    # 特記事項の別CSV分離は廃止した。関連キーが残っていればエラーにして
    # 気づけるようにする(黙って無視すると意図した分離が起きず紛らわしい)。
    _removed = [k for k in ("notes_rules", "notes_fields",
                            "notes_header_labels") if k in p]
    if _removed:
        raise ProfileError(
            tr(("[{profile}] {v} は廃止されました(特記事項の別CSV分離は削除)"
                "。該当ルールは通常の項目としてoutput_columns "
                "/ rules に含めてください。"),
               profile=profile,
               v=', '.join(_removed)))

    # 正規化戦略(未指定なら既定 = 日本語帳票向け)
    text_normalize_name = str(p.get("text_normalize",
                                    text_normalize.DEFAULT_STRATEGY))
    try:
        text_normalize.get(text_normalize_name)
    except KeyError as e:
        raise ProfileError(f"[{profile}] text_normalize: {e}") from e

    # cleanup ステップ(未指定なら既定)
    cleanup_steps = tuple(p.get("cleanup", DEFAULT_CLEANUP))
    for st in cleanup_steps:
        if st not in CLEANUP_STEPS:
            raise ProfileError(
                tr(("[{profile}] cleanup の未知のステップ {st!r} "
                    "(使えるのは {v})"),
                   profile=profile,
                   st=st,
                   v=', '.join(CLEANUP_STEPS)))

    reps = []
    for ri, rr in enumerate(p.get("value_replacements", [])):
        try:
            rx = re.compile(str(rr[0]))
            rx.sub(str(rr[1]), "")      # 置換後の書式(\\1 等)もここで確かめる
            reps.append((rx, str(rr[1])))
        except (re.error, IndexError) as e:
            raise ProfileError(
                tr(("[{profile}] value_replacements[{ri}] "
                    "正規表現エラー: {e}"),
                   profile=profile,
                   ri=ri,
                   e=e)
            ) from e

    # 見出し文字列は、セル値と同じ正規化をかけてから持つ。セル側だけを
    # 正規化していたため、設定に全角で「１．部品」とシートどおりに書くと
    # (セルは "1.部品" に正規化されるので)決して一致せず、そのセクションの
    # 必須項目が全てNG1になっていた。前後の空白も照合の対象外にする。
    _norm = text_normalize.get(text_normalize_name)
    header_match = p.get("header_match", "exact")

    def _norm_key(text) -> str:
        return header_key(_norm(str(text)), header_match)

    if not section_headers:
        raise ProfileError(
            tr(("[{profile}] section_headers が空です。"
                "見出しを1つ以上指定してください(例: [[\"1.部品\", "
                "1]])"),
               profile=profile))
    header_to_section: dict[str, int] = {}
    for row in section_headers:
        if len(row) != 2 or not isinstance(row[1], int):
            raise ProfileError(tr(("[{profile}] section_headers 行が不正:"
                                   " {row!r}"),
                                  profile=profile,
                                  row=row))
        key = _norm_key(row[0])
        if header_to_section.get(key, row[1]) != row[1]:
            raise ProfileError(
                tr(("[{profile}] section_headers: 見出し "
                    "{v!r} が正規化後に別の見出しと同じ文字列 {key!r} "
                    "になり、セクション番号が食い違っています({v2} と {v3})"),
                   profile=profile,
                   v=str(row[0]),
                   key=key,
                   v2=header_to_section[key],
                   v3=row[1]))
        header_to_section[key] = row[1]
    max_section = max(header_to_section.values())

    # --- include(合成)の解決 -------------------------------------------
    # [rule_groups.<名前>] の rules を include = ["名前", ...] で取り込む。
    # 継承(extends)ではなく合成: 上書き・シャドーイングは存在せず、
    # 取り込んだ部品のルールと自プロファイルのルールをセクション単位で
    # 単純連結する。同一ルールの二重定義は事故として即エラーにする。
    rules: list[list[Rule]] = []
    provenance: dict = {}
    groups_table = params.get("rule_groups", {})

    def _merge(rules_shape: list, where: str) -> None:
        for gi, group in enumerate(rules_shape):
            while len(rules) <= gi:
                rules.append([])
            for ri, row in enumerate(group):
                rule = _parse_rule(row, f"{where}[{gi}][{ri}]")
                key = (gi, rule.pattern, rule.mode, rule.offsets,
                       rule.name, rule.occurrence)
                for existing in rules[gi]:
                    ekey = (gi, existing.pattern, existing.mode,
                            existing.offsets, existing.name,
                            existing.occurrence)
                    if key == ekey:
                        raise ProfileError(
                            tr(("{where}[{gi}][{ri}]: 同一ルールが二重定義されています(既出:"
                                " {v})。includeの重複か、部品と本体の重複です: "
                                "{pattern!r}"),
                               where=where,
                               gi=gi,
                               ri=ri,
                               v=provenance.get(id(existing), '?'),
                               pattern=rule.pattern))
                rules[gi].append(rule)
                provenance[id(rule)] = where

    for inc in p.get("include", []):
        if inc not in groups_table:
            raise ProfileError(
                tr(("[{profile}] include = {inc!r} "
                    "に対応する [rule_groups.{inc}] がありません "
                    "(定義済み: {v})"),
                   profile=profile,
                   inc=inc,
                   v=', '.join(groups_table) or tr("なし")))
        _merge(groups_table[inc].get("rules", []),
               f"[rule_groups.{inc}] rules")
    _merge(rules_src, f"[{profile}] rules")
    uses_format = any(r.mode in (MODE_FORMAT, MODE_FORMAT_ALT)
                      for g in rules for r in g)

    n_sections = max_section + 1
    if len(rules) > n_sections:
        # 余ったグループは評価されない(対応するセクションが無い)のに、
        # 見出しだけは全グループ分できてしまい、ヘッダとデータの列数が
        # 食い違う。値が別の見出しの下に入るCSVを黙って出すより止める。
        raise ProfileError(
            tr(("[{profile}] rules のグループ数({v})が "
                "セクション数({n_sections} = section_headers "
                "の最大番号 + 1)より多いです。余ったグループは評価されず、"
                "CSVの列がずれます。section_headers に見出しを足すか、"
                "rules のグループを減らしてください"),
               profile=profile,
               v=len(rules),
               n_sections=n_sections))
    if len(rules) < n_sections:
        logger.warning(
            tr(("[{0}] rules グループ数({1}) が セクション数({2})"
                " より少ないです。ルールの無いセクションは抽出されません。"), profile, len(rules), n_sections))
    if len(ignore_words) < n_sections:
        ignore_words = list(ignore_words) + [[]] * (n_sections
                                                    - len(ignore_words))

    index_opt = ["missing_info0", "missing_info1"]
    header0: list[str] = []
    header1: list[str] = []
    section_names: list[str] = []

    if output_columns is not None:
        # 明示指定(v3互換): output_columns をそのまま使う
        col_source = [(sec_name, list(cols))
                      for sec_name, cols in output_columns]
        # 列見出しは「1ルール=1列」の並びにそのまま被せるので、数が合わ
        # ないと値が隣の見出しの下へずれる(しかも何も警告されない)。
        # セクション数と、セクションごとの列数の両方を読み込み時に確かめる。
        if len(col_source) != len(rules):
            raise ProfileError(
                tr(("[{profile}] output_columns のセクション数({v})"
                    "が rules のグループ数({v2})と一致しません。CSVの列がずれます"),
                   profile=profile,
                   v=len(col_source),
                   v2=len(rules)))
        for si, ((sec_name, cols), group) in enumerate(zip(col_source,
                                                           rules)):
            n_out = sum(1 for r in group if r.output)
            if len(cols) != n_out:
                raise ProfileError(
                    tr(("[{profile}] output_columns[{si}]({sec_name!r})"
                        "の列数({v})が、rules[{si}] の出力ルール数({n_out})"
                        "と一致しません。CSVの列がずれます。列見出しを直すか、output_columns "
                        "を省略してルールの column / name から自動生成させてください"),
                       profile=profile,
                       si=si,
                       sec_name=sec_name,
                       v=len(cols),
                       n_out=n_out))
        # 消化専用ルールの列名が書かれていると、ヘッダに在るのに値が
        # 出ない列ができて桁がずれる。読み込み時に弾く。
        listed = {str(c) for _sec, cols in output_columns for c in cols}
        for si, group in enumerate(rules):
            for r in group:
                if not r.output and r.column_name in listed:
                    raise ProfileError(
                        tr(("[{profile}] rules[{si}] {name!r}:"
                            " output = false のルールの列名 {column_name!r} "
                            "は output_columns に書けません(列を作らないため)"),
                           profile=profile,
                           si=si,
                           name=r.name,
                           column_name=r.column_name))
    else:
        # v4: セクション見出しと各ルールの column_name から自動生成。
        # セクション見出しは section_headers の記述順で、同じ番号の最初の
        # ものを採用する(0番目=概要は section_headers に現れないため補う)。
        first_label: dict[int, str] = {}
        for row in section_headers:
            first_label.setdefault(row[1], str(row[0]))
        col_source = []
        for si, group in enumerate(rules):
            # output=false(消化専用)のルールは列を作らない
            cols = [r.column_name for r in group if r.output]
            label = first_label.get(si, "0.概要" if si == 0 else str(si))
            col_source.append((label, cols))

    for sec_name, cols in col_source:
        section_names.append(sec_name)
        header0.extend([sec_name] + [""] * (len(cols) + len(index_opt) - 1))
        header1.extend(list(cols) + index_opt)

    # --- 条件付き必須の条件([<プロファイル>.when.<名前>])------------------
    conditions: dict[str, Condition] = {}
    for cname, ctable in (p.get("when") or {}).items():
        if not isinstance(ctable, dict):
            raise ProfileError(
                tr("[{profile}.when.{cname}] はテーブルで書いてください",
                   profile=profile,
                   cname=cname))
        ops = [k for k in ("equals", "in", "matches") if k in ctable]
        comp = [k for k in COMPOSE_KEYS if k in ctable]

        if comp and (ops or "rule" in ctable):
            # 混在を禁じる理由: 結合方法が設定から読み取れず、プレビューの
            # 「引き金と採用値」も1つに定まらなくなる。部品に名前を付けて
            # 分ければ、各段が1つの明確な意味を持ち、判定の内訳も辿れる。
            raise ProfileError(
                tr(("[{profile}.when.{cname}]: 自前の比較(rule "
                    "/ equals / in / matches)と合成({v})"
                    "は同じ条件に混ぜられません。部品に名前を付けて分けてください"),
                   profile=profile,
                   cname=cname,
                   v=' / '.join(COMPOSE_KEYS)))

        if comp:
            members: dict[str, tuple] = {}
            for key in comp:
                raw = ctable[key]
                if not isinstance(raw, (list, tuple)) or not raw:
                    raise ProfileError(
                        tr("[{profile}.when.{cname}] {key} は空でない配列です",
                           profile=profile,
                           cname=cname,
                           key=key))
                members[key] = tuple(str(x) for x in raw)
            conditions[cname] = Condition(
                name=cname,
                all_of=members.get("all_of", ()),
                any_of=members.get("any_of", ()),
                none_of=members.get("none_of", ()),
            )
            continue

        target = ctable.get("rule")
        if not target:
            raise ProfileError(
                tr(("[{profile}.when.{cname}]: 参照先の "
                    "rule は必須です"),
                   profile=profile,
                   cname=cname))
        if len(ops) != 1:
            raise ProfileError(
                tr(("[{profile}.when.{cname}]: equals "
                    "/ in / matches のいずれか1つだけを指定してください(現在:"
                    " {v})"),
                   profile=profile,
                   cname=cname,
                   v=ops or tr("なし")))
        rx = None
        if "matches" in ctable:
            try:
                rx = re.compile(str(ctable["matches"]))
            except re.error as e:
                raise ProfileError(
                    tr(("[{profile}.when.{cname}] matches "
                        "正規表現エラー: {e}"),
                       profile=profile,
                       cname=cname,
                       e=e)
                ) from e
        conditions[cname] = Condition(
            name=cname,
            rule=str(target),
            equals=(str(ctable["equals"]) if "equals" in ctable else None),
            in_=tuple(str(x) for x in ctable.get("in", ())),
            matches=rx,
        )

    # 合成条件の参照検証・循環検出・評価順の確定
    cond_order = _resolve_condition_order(conditions, profile)

    # 参照整合性の検証: required の条件名が定義済みか、
    # 条件の参照先ルール名が実在するか
    all_rule_names = {r.name for g in rules for r in g}
    for g in rules:
        for r in g:
            cond = r.conditional
            if cond and cond not in conditions:
                raise ProfileError(
                    tr(("[{profile}] ルール {name!r} の required "
                        "= {cond!r} に対応する [{profile}.when.{cond}] "
                        "がありません(定義済み: {v})"),
                       profile=profile,
                       name=r.name,
                       cond=cond,
                       v=', '.join(conditions) or tr("なし")))
    for cname, cond in conditions.items():
        if cond.is_composite:
            continue                # 合成条件はルールを直接参照しない
        if cond.rule not in all_rule_names:
            raise ProfileError(
                tr(("[{profile}.when.{cname}]: 参照先ルール "
                    "{rule!r} が存在しません"),
                   profile=profile,
                   cname=cname,
                   rule=cond.rule))

    return Profile(
        name=profile,
        section_names=section_names,
        header_rows=(header0, header1),
        header_to_section=header_to_section,
        max_section=max_section,
        rules=rules,
        ignore_words=[{_norm_key(x) for x in w} for w in ignore_words],
        skip_sheets=skip_sheets,
        value_replacements=tuple(reps),
        cleanup_steps=cleanup_steps,
        text_normalize=text_normalize_name,
        uses_format_mode=uses_format,
        conditions=conditions,
        cond_order=tuple(cond_order),
        provenance=provenance,
        scan_missing_sections=bool(params[profile].get(
            "scan_missing_sections", False)),
        header_match=header_match,
        max_row=_read_limit(params, profile, "max_row"),
        max_col=_read_limit(params, profile, "max_col"),
        stamp=ConfigStamp.of(toml_path),
    )


# ---------------------------------------------------------------------------
# 表示形式パーサ(calamineが返さない数値書式をxlsxのXMLから直接取得)
# ---------------------------------------------------------------------------

_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_CELL_REF_RE = re.compile(r"([A-Z]+)(\d+)")


def _col_to_num(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def _builtin_format(num_fmt_id: Optional[str]) -> Optional[str]:
    """Excel組み込みの numFmtId を書式文字列に変換する。

    表の実体は chozu.formats(調査モジュール)に置き、二重管理を避ける。
    """
    from chozu.formats import BUILTIN_FORMATS
    try:
        return BUILTIN_FORMATS.get(int(num_fmt_id))
    except (TypeError, ValueError):
        return None


class NumberFormatReader:
    """xlsx/xlsm内のOOXML(xl/styles.xml等)を直接読み、数値セルの
    カスタム表示形式を取得する。

    MODE_FORMAT系ルールがあるプロファイルでのみ使用。シート単位で遅延パース。

    このパーサは xlsx/xlsm のZIP+OOXML構造専用。xls(バイナリ形式)や
    ods(ODF形式、xl/styles.xmlを持たない)では書式を取得できないため、
    構築時に警告を出したうえで「書式なし」として動作を続ける
    ―― MODE_FORMATルールは値がそのまま(書式未適用)で出力される。
    """

    #: このパーサが対応する拡張子(xlsx/xlsm はOOXML+ZIPで共通の構造を持つ)
    SUPPORTED_EXTENSIONS = frozenset({".xlsx", ".xlsm"})

    def __init__(self, xlsx_path: Path):
        self.path = xlsx_path
        self._sheet_files: dict[str, str] = {}
        self._xf_formats: list[Optional[str]] = []
        self._cache: dict[str, dict[tuple[int, int], str]] = {}
        self._unsupported = xlsx_path.suffix.lower() not in self.SUPPORTED_EXTENSIONS
        if self._unsupported:
            logger.warning(
                tr("{0}: 表示形式の再現(mode=\"format\")は {1} 形式に"
                   "対応していません(xlsx/xlsmのみ)。該当ルールは書式なしの"
                   "値をそのまま出力します。", xlsx_path.name, xlsx_path.suffix))
            return
        try:
            self._load_meta()
        except (KeyError, zipfile.BadZipFile, ET.ParseError) as e:
            logger.warning(
                tr("{0}: 表示形式の読み取りに失敗しました({1})。該当ルールは書式なしの値をそのまま出力します。", xlsx_path.name, e))
            self._unsupported = True

    def _load_meta(self) -> None:
        with zipfile.ZipFile(self.path) as z:
            custom: dict[str, str] = {}
            root = ET.fromstring(z.read("xl/styles.xml"))
            for nf in root.iter(f"{_NS}numFmt"):
                custom[nf.get("numFmtId")] = nf.get("formatCode", "")
            cellxfs = root.find(f"{_NS}cellXfs")
            if cellxfs is not None:
                for xf in cellxfs.findall(f"{_NS}xf"):
                    fid = xf.get("numFmtId")
                    if fid in custom:
                        self._xf_formats.append(custom[fid])
                    else:
                        # 組み込み書式(0%、#,##0 等)は styles.xml に定義が
                        # 書かれないため、ID→書式の表から引く。これが無いと
                        # 組み込み書式のセルは書式なし扱いになる。
                        self._xf_formats.append(_builtin_format(fid))

            self._sheet_files.update(_sheet_xml_paths(z))

    def formats_for(self, sheet_name: str) -> dict[tuple[int, int], str]:
        """シート内の (行,列) → カスタム書式(引用リテラル入りのみ)。

        xlsx/xlsm以外、または読み取りに失敗した場合は常に空を返す
        (MODE_FORMATルールは書式なしの値として動作を続ける)。
        """
        if self._unsupported:
            return {}
        if sheet_name in self._cache:
            return self._cache[sheet_name]
        fmts: dict[tuple[int, int], str] = {}
        xml_path = self._sheet_files.get(sheet_name)
        if xml_path:
            with zipfile.ZipFile(self.path) as z, z.open(xml_path) as f:
                for _, el in ET.iterparse(f):
                    if el.tag != f"{_NS}c":
                        continue
                    s = el.get("s")
                    t = el.get("t")
                    if s is not None and (t is None or t == "n"):
                        try:
                            fmt = self._xf_formats[int(s)]
                        except (IndexError, ValueError):
                            fmt = None
                        # ここでは捨てずに拾う。適用するかは format_number が
                        # 判断する ―― 日付書式に mode="format" を当てている
                        # ことを検知して警告するには、書式が届く必要がある。
                        if fmt and (is_date_format(fmt)
                                    or any(format_plan(fmt))
                                    or ";" in fmt):   # 負/0 用のセクション(申告用)
                            m = _CELL_REF_RE.match(el.get("r", ""))
                            if m:
                                fmts[(int(m.group(2)),
                                      _col_to_num(m.group(1)))] = fmt
                    el.clear()
        self._cache[sheet_name] = fmts
        return fmts


# ---------------------------------------------------------------------------
# ブック/シート読み取り
# ---------------------------------------------------------------------------

#: 1シートの使用範囲(行数×列数)の上限。読み取りライブラリは使用範囲を
#: 密な表として確保するため、右端と下端に1つずつセルが残っているだけで
#: (A1:XFD1048576 = 約171億セル)数百GBを確保しようとして、Python から
#: 捕捉できない形でプロセスごと落ちる。そうなる前に止めて理由を伝える。
MAX_SHEET_CELLS = 100_000_000

_DIMENSION_RE = re.compile(
    rb'<dimension\b[^>]*\bref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"')


def _sheet_xml_paths(z: zipfile.ZipFile) -> dict[str, str]:
    """シート名 → ブック内のXMLパス(xlsx/xlsm)。"""
    rels: dict[str, str] = {}
    rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    for rel in rels_root:
        target = rel.get("Target", "")
        if target.startswith("/"):
            target = target.lstrip("/")
        elif not target.startswith("xl/"):
            target = "xl/" + target
        rels[rel.get("Id")] = target
    out: dict[str, str] = {}
    wb_root = ET.fromstring(z.read("xl/workbook.xml"))
    for sh in wb_root.iter(f"{_NS}sheet"):
        rid = sh.get(f"{_NS_R}id")
        if rid in rels:
            out[sh.get("name")] = rels[rid]
    return out


def _sheet_extent(z: zipfile.ZipFile, xml_path: str
                  ) -> Optional[tuple[int, int]]:
    """シートXMLから使用範囲の (最終行, 最終列) を安く求める。分からなければ None。

    まず先頭付近の <dimension ref="A1:F40"/> を読む(Excel も openpyxl も
    必ず書く)。無い場合だけセル参照を流し読みする。
    """
    try:
        with z.open(xml_path) as f:
            head = f.read(16384)
            m = _DIMENSION_RE.search(head)
            if m:
                c1, r1, c2, r2 = m.groups()
                last_col = _col_to_num((c2 or c1).decode("ascii"))
                last_row = int(r2 or r1)
                return last_row, last_col
        last_row = last_col = 0
        with z.open(xml_path) as f:
            for _, el in ET.iterparse(f):
                if el.tag == f"{_NS}c":
                    cm = _CELL_REF_RE.match(el.get("r", ""))
                    if cm:
                        last_col = max(last_col, _col_to_num(cm.group(1)))
                        last_row = max(last_row, int(cm.group(2)))
                    el.clear()
        return last_row, last_col
    except (KeyError, ET.ParseError, zipfile.BadZipFile, ValueError,
            OSError):
        return None     # 判定できないときは従来どおり読みに行く


def _read_limited(sheet, max_row: Optional[int],
                  max_col: Optional[int]) -> list[list]:
    """A1 から max_row 行・max_col 列までを読む(to_python(skip_empty_area=False)
    と同じ形で、外側を切り落とす)。

    calamine はシートを開いた時点で使用範囲全体を確保するので、これで
    「右端・下端に離れたセルが残ったシート」を読めるようにはならない
    (そのシートは sheet_index が先に SheetError にする)。"""
    grid = sheet.to_python(skip_empty_area=False, nrows=max_row)
    if max_col is not None:
        grid = [row[:max_col] for row in grid]
    return grid


class OutsideCells(NamedTuple):
    """1シートで、max_row / max_col の外にあって読まなかった値のあるセル。

    値そのものは持たない(画面やログにも出さない)。人が範囲を見直すために
    要るのは「あるか・いくつか・どこからか」だけで、値は機密のことがある。
    """
    sheet: str
    cells: int      # 値のあるセルの数(結合セルは値を持つ左上の1つ)
    row: int        # 最初のセル(上の行から、同じ行では左から)
    col: int

    @property
    def a1(self) -> str:
        return f"{_num_to_col(self.col)}{self.row}"


def _count_outside(sheet, max_row: Optional[int],
                   max_col: Optional[int]) -> tuple[int, int, int]:
    """max_row / max_col の外にある、値のあるセルを数える。

    戻り値: (数, 最初のセルの行, 列)。無ければ (0, 0, 0)。
    全体を読み込まず1行ずつ流して数えるので、メモリは増えない。
    """
    if sheet.start is None or sheet.end is None:        # 空のシート
        return 0, 0, 0
    if ((max_row is None or sheet.end[0] < max_row)
            and (max_col is None or sheet.end[1] < max_col)):
        return 0, 0, 0                                  # 使用範囲が上限の内側
    left = sheet.start[1]       # iter_rows の列は、使用範囲の左端から始まる
    count = row0 = col0 = 0
    for r, row in enumerate(sheet.iter_rows(), start=1):
        if row.count("") == len(row):                   # 空行を速く飛ばす
            continue
        skip = 0
        if max_row is None or r <= max_row:
            if max_col is None:
                continue
            skip = max(0, max_col - left)
        for c, v in enumerate(row[skip:], start=left + skip + 1):
            if v is None or v == "" or not is_valid_cell(to_text(v)):
                continue
            if not count:
                row0, col0 = r, c
            count += 1
    return count, row0, col0


def log_outside(found: "Iterable[OutsideCells]") -> None:
    """上限の外に読んでいない値があることを、まとめて1行でログに出す。

    抽出・プレビュー・dump・try で同じ文を使う。値そのものは出さない。
    """
    found = list(found)
    if found:
        logger.warning(
            tr("max_row / max_col の外に、読んでいない値があります"
               "({sheets}シート、{cells}セル。最初はシート {sheet!r} の {a1})。"
               "必要な値なら上限を広げてください",
               sheets=len(found), cells=sum(o.cells for o in found),
               sheet=found[0].sheet, a1=found[0].a1))


def _num_to_col(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out or "A"


class WorkbookReader:
    """calamine + 表示形式パーサをまとめたブックリーダ。"""

    def __init__(self, path: str | Path, need_formats: bool,
                 normalizer: Optional[Callable[[str], str]] = None,
                 max_row: Optional[int] = None,
                 max_col: Optional[int] = None):
        self.path = Path(path)
        # 読み取る範囲の上限(プロファイルの max_row / max_col)。None = 上限なし
        self.max_row = max_row
        self.max_col = max_col
        # これまでに読んだシートで、上限の外に値があったもの(シート名 → 数と位置)
        self.outside: dict[str, OutsideCells] = {}
        # 開けないブックは、ライブラリ内部の例外(ZipError 等)のまま出すと
        # 利用者には意味が伝わらず、--format json の呼び出し側は空の出力を
        # 受け取る。想定内の失敗として SheetError にまとめる。
        if not self.path.exists():
            raise SheetError(tr("入力ファイルがありません: {path}", path=self.path))
        if self.path.is_dir():
            raise SheetError(
                tr(("入力がフォルダです: {path}\n"
                    "ブックを指定してください(例: {path}/*.xlsx)"),
                   path=self.path))
        try:
            self.wb = CalamineWorkbook.from_path(str(self.path))
            self.sheet_names: list[str] = self.wb.sheet_names
        except Exception as e:
            raise SheetError(
                tr(("{name}: ブックを開けません({e})。\n"
                    "対応している形式(xlsx / xlsm / xls / ods)"
                    "か、壊れていないか、パスワードで保護されていないかを確認してください"),
                   name=self.path.name,
                   e=e)) from e
        self._extents: Optional[dict[str, Optional[tuple[int, int]]]] = None
        self.formats = NumberFormatReader(self.path) if need_formats else None
        self._date1904: Optional[bool] = None   # 最初の sheet_index で調べる
        # セル値の正規化戦略(プロファイルの text_normalize で決まる)
        self.normalizer = (normalizer
                           or text_normalize.get(text_normalize.DEFAULT_STRATEGY))

    def _extent_of(self, name: str) -> Optional[tuple[int, int]]:
        """シートの使用範囲 (最終行, 最終列)。xlsx/xlsm 以外や不明なら None。

        ZIPは1度だけ開いて使い回す(シートごとに開き直すと、数千シートの
        ブックでは目次の読み直しだけで数秒かかる)。
        """
        if self._extents is None:
            self._extents = {}
            self._xml_paths: dict[str, str] = {}
            self._zip: Optional[zipfile.ZipFile] = None
            if self.path.suffix.lower() in NumberFormatReader.SUPPORTED_EXTENSIONS:
                try:
                    self._zip = zipfile.ZipFile(self.path)
                    self._xml_paths = _sheet_xml_paths(self._zip)
                except (KeyError, ET.ParseError, zipfile.BadZipFile, OSError):
                    self._xml_paths = {}
        if name not in self._extents:
            xml_path = self._xml_paths.get(name)
            self._extents[name] = (_sheet_extent(self._zip, xml_path)
                                   if xml_path and self._zip else None)
        return self._extents[name]

    def close(self) -> None:
        """使用範囲の確認用に開いたZIPを閉じる(以後も読み取りは続けられる)。"""
        z = getattr(self, "_zip", None)
        if z is not None:
            z.close()
            self._zip = None
            self._extents = None

    def __del__(self):  # pragma: no cover - 後始末
        try:
            self.close()
        except Exception:
            pass

    def sheet_index(self, name: str) -> "SheetIndex":
        if name not in self.sheet_names:
            raise SheetError(
                tr("{name}: シート {name2!r} がありません(在るのは: {v})",
                   name=self.path.name,
                   name2=name,
                   v=', '.join(map(repr, self.sheet_names))))
        ext = self._extent_of(name)
        # 読み取る範囲の上限(max_row / max_col)を書いても、calamine はシートを
        # 開いた時点で使用範囲全体を確保する。だからこの確認は使用範囲そのもので行う
        if ext is not None and ext[0] * ext[1] > MAX_SHEET_CELLS:
            raise SheetError(
                tr(("{name}: シート {name2!r} の使用範囲が広すぎて読めません(A1:"
                    "{v}{v2} = {v3:,}セル、上限 {MAX_SHEET_CELLS:,})"
                    "。\n"
                    "帳票から離れた右端・下端にセルが残っています。Excelで不要な行・列を削除して保存し直すか、"
                    "このシートを skip_sheets に入れてください(max_row "
                    "/ max_col では読めるようになりません)"),
                   name=self.path.name,
                   name2=name,
                   v=_num_to_col(ext[1]),
                   v2=ext[0],
                   v3=ext[0] * ext[1],
                   MAX_SHEET_CELLS=MAX_SHEET_CELLS))
        outside = (0, 0, 0)
        try:
            sheet = self.wb.get_sheet_by_name(name)
            if self.max_row is None and self.max_col is None:
                grid = sheet.to_python(skip_empty_area=False)
            else:
                grid = _read_limited(sheet, self.max_row, self.max_col)
                outside = _count_outside(sheet, self.max_row, self.max_col)
        except Exception as e:
            raise SheetError(
                tr(("{name}: シート {name2!r} を読めません({e})"
                    "。ブックが壊れている可能性があります"),
                   name=self.path.name,
                   name2=name,
                   e=e)) from e
        fmts = self.formats.formats_for(name) if self.formats else {}
        index = SheetIndex(grid, fmts, self.normalizer)
        index.formats_available = (self.formats is not None
                                   and not self.formats._unsupported)
        if outside[0]:
            index.outside = self.outside[name] = OutsideCells(name, *outside)
        index.excel_1900 = self.path.suffix.lower() != ".ods"
        if self._date1904 is None:
            self._date1904 = workbook_date1904(self.path)
        index.date1904 = self._date1904
        return index


class SheetIndex:
    """シートグリッドの生値・正規化値キャッシュ。抽出はこれだけで完結する。"""

    #: 表示形式を読めたか(False: xls / ods など。mode="format" は素の値になる)。
    #: WorkbookReader が設定する。直接作ったときは「読めた」扱い。
    formats_available: bool = True
    #: Excel の1900年日付システムのブックか(False: ods)。シリアル 1〜60 の
    #: 申告(date-serial-1900)を出すかどうかに使う。
    excel_1900: bool = True
    #: 1904年日付システムのブックか。日付の書式が無い数値を日付にするときの
    #: 基準日と、date-serial-1900 を出すかどうかに使う。
    date1904: bool = False
    #: max_row / max_col の外にあって読まなかった値(無ければ None)。
    outside: Optional[OutsideCells] = None

    def __init__(self, grid: list[list], fmts: dict[tuple[int, int], str],
                 normalizer: Optional[Callable[[str], str]] = None):
        norm = normalizer or text_normalize.get(text_normalize.DEFAULT_STRATEGY)
        self.rows: dict[int, list[tuple[int, str]]] = {}  # 行→[(列,正規化値)]
        self.raw: dict[tuple[int, int], object] = {}      # 生値
        self.fmt = fmts                                   # 数値セルの表示形式
        self.last_row = 0
        self.last_col = 0

        for r, row in enumerate(grid, start=1):
            cells: list[tuple[int, str]] = []
            for c, v in enumerate(row, start=1):
                if v is None or v == "":
                    continue
                self.raw[(r, c)] = v
                if isinstance(v, str):
                    cells.append((c, norm(v)))
                else:
                    cells.append((c, to_text(v)))
            if cells:
                self.rows[r] = cells
                self.last_row = r
                self.last_col = max(self.last_col, cells[-1][0])

    def iter_range(self, r0: int, r1: int) -> Iterator[tuple[int, int, str]]:
        """行 r0..r1 の非空セルを (行, 列, 正規化値) で行→列順に返す。"""
        for r in range(r0, r1 + 1):
            for c, v in self.rows.get(r, ()):
                yield r, c, v

    def first_cell_of_row(self, r: int) -> Optional[tuple[int, str]]:
        cells = self.rows.get(r)
        return cells[0] if cells else None


def compute_section_ranges(index: SheetIndex,
                           profile: Profile) -> list[tuple[int, int]]:
    """セクション見出しの位置から各セクションの行範囲を求める。

    戻り値: 長さ max_section+1 の [(開始行, 終了行), ...]。

    見出しが見つからないセクションは、既定では空範囲になる(そのセクションの
    必須項目は全てNG1)。プロファイルで scan_missing_sections = true を指定
    すると、代わりに **見出しが確定していない範囲** を探索範囲として割り当て
    る ―― 見出しの表記ゆれで区画が取れなかっただけで、中身はそこに在ること
    が多いため。
    """
    return _section_layout(index, profile)[0]


def _section_layout(index: SheetIndex, profile: Profile,
                    ) -> tuple[list[tuple[int, int]], frozenset]:
    """(各セクションの行範囲, 救済されたセクション番号の集合) を返す。

    「救済された」= 見出しが見つからず、scan_missing_sections によって
    隣のセクションと重なる範囲を割り当てられたセクション。重なっている
    以上、他セクションが使ったセルを取らない・余りセルを二重に数えない
    といった扱いが要るので、抽出側が区別できるように返す。
    """
    found: dict[int, int] = {}
    for r in sorted(index.rows):
        cell = index.first_cell_of_row(r)
        if cell is None:
            continue
        sec = profile.header_to_section.get(
            header_key(cell[1], profile.header_match))
        if sec is not None:
            found.setdefault(sec, r)

    last_row = index.last_row
    rescued: set[int] = set()

    def next_found_row(after_sec: int) -> int:
        for n in range(after_sec + 1, profile.max_section + 1):
            if n in found:
                return found[n]
        return last_row + 1

    def prev_found_row(before_sec: int) -> int:
        """直前に見つかった見出しの行(無ければ1=シート先頭)。"""
        for n in range(before_sec - 1, 0, -1):
            if n in found:
                return found[n]
        return 1

    ranges: list[tuple[int, int]] = [(1, next_found_row(0) - 1)]
    for n in range(1, profile.max_section + 1):
        if n in found:
            ranges.append((found[n], next_found_row(n) - 1))
        elif profile.scan_missing_sections:
            # 未検出セクションの中身は「直前の確定見出し〜次の確定見出しの
            # 手前」に在るはず。その範囲を丸ごと探索対象にする。前後の
            # セクションと範囲が重なるので、他セクションが使ったセルを
            # 取らないよう extract_sheet 側で排他する(rescued で伝える)。
            ranges.append((prev_found_row(n), next_found_row(n) - 1))
            rescued.add(n)
        else:
            nxt = next_found_row(n)
            ranges.append((nxt, nxt - 1))
    return ranges, frozenset(rescued)


# ---------------------------------------------------------------------------
# 値の取り出し(検出モード別)
# ---------------------------------------------------------------------------

#: Excel の1900年日付システムでの表示(シリアル 1 = 1900-01-01)。
#: 1900年を誤ってうるう年として扱うため、60 は実在しない 1900-02-29 になる。
_EXCEL_1900_BASE = date(1899, 12, 31)


def _excel_1900_label(serial: int) -> str:
    if serial == 60:
        return "1900-02-29"
    return str(_EXCEL_1900_BASE + timedelta(days=serial if serial < 60 else serial - 1))


def _cell_as_date_str(raw) -> str:
    """mode="date" の値(申告なしの簡易版。互換のため残す)。"""
    value, _kind, _note = _date_value(raw)
    return value if value is not None else ""


_EXCEL_EPOCH_1904 = datetime(1904, 1, 1)  # 1904年日付システムの基準日


def workbook_date1904(path) -> bool:
    """xlsx / xlsm が1904年日付システムか(workbook.xml の date1904)。

    それ以外の形式や、読めないときは False(1900年日付システム扱い)。
    """
    p = Path(path)
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        return False
    try:
        with zipfile.ZipFile(p) as z:
            head = z.read("xl/workbook.xml")[:4096].decode("utf-8", "replace")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    m = re.search(r'date1904\s*=\s*"([^"]*)"', head)
    return bool(m) and m.group(1).strip().lower() in ("1", "true")


def _date_value(raw, excel_1900: bool = True, date1904: bool = False
                ) -> tuple[Optional[str], Optional[str], str]:
    """mode="date" の値を作る。戻り値は (値, 申告の種別, 補足)。

    値が None のときは「日付として表せない」ので空にする(必須なら NG2)。
    読み取りライブラリは、日付の書式が付いたセルを date / datetime で、
    時刻の書式を time で、経過時間の書式を timedelta で返す。数値のまま
    返ってきたら、そのセルには日付の書式が付いていない。
    """
    if isinstance(raw, bool):              # bool は int の一種なので先に見る
        return None, "date-bool", ""
    if isinstance(raw, datetime):
        return raw.strftime("%Y-%m-%d"), None, ""
    if isinstance(raw, date):
        return raw.strftime("%Y-%m-%d"), None, ""
    if isinstance(raw, (dt_time, timedelta)):
        return str(raw), "date-time-only", ""
    if isinstance(raw, (int, float)):
        f = float(raw)
        if not math.isfinite(f) or f < 0:
            return None, "date-unconvertible", ""
        epoch = _EXCEL_EPOCH_1904 if date1904 else _EXCEL_EPOCH
        try:
            value = str((epoch + timedelta(days=f)).date())
        except (ValueError, OverflowError):
            return None, "date-unconvertible", ""
        serial = int(f)
        # 1900年日付システムだけの話(実在しない1900-02-29)。1904年のブックは対象外
        if excel_1900 and not date1904 and 1 <= serial <= 60:
            return value, "date-serial-1900", _excel_1900_label(serial)
        return value, "date-from-number", ""
    return str(raw), None, ""      # 文字列は解釈しない(書かれたとおり出す)


def _resolve_range_offsets(offsets: tuple, lm_row: int, lm_col: int,
                           section_end: int, index: SheetIndex,
                           ) -> tuple[int, int, int, int, str, bool]:
    """MODE_RANGE のオフセット解決。"F" は「セクション/シート端まで」。

    戻り値末尾の open_rows は行方向が "F"(開放範囲)だったかどうか。
    開放範囲は他ルールのランドマーク行で打ち切る対象になる。
    """
    sep = str(offsets[4]) if len(offsets) >= 5 else "/"
    dr0, dc0, dr1, dc1 = offsets[:4]
    open_rows = dr1 == "F"
    if dr0 == "F":
        dr0 = 0
    if dc0 == "F":
        dc0 = 0
    if dr1 == "F":
        dr1 = section_end - lm_row
    if dc1 == "F":
        dc1 = index.last_col - lm_col
    return int(dr0), int(dc0), int(dr1), int(dc1), sep, open_rows


#: 文字の種類だけで見たセルの形(意味は推し量らない)。
#: UNUSED の下ごしらえ(トレース・実行結果の JSON)と、init の「優先度低」の判定で共有。
TEXT_SHAPES = ("blank", "symbol", "value", "text")
_SHAPE_WS_RE = re.compile(r"\s+")
_SHAPE_CODE_RE = re.compile(r"[A-Za-z0-9\-_/.:#()\s]+")


def text_shape(text) -> str:
    """セルの文字列を、文字の種類だけで4つに分ける。

      blank   空白だけ
      symbol  文字(かな・漢字・英字)も数字も無い(★ ? - - - ※ など。長音符は記号扱い)
      value   英数字と記号だけで、数字を含む(P-01、12.5 など)
      text    上のどれでもない(ラベルや文の可能性があるもの)
    それが見出しなのか、拾うべき項目なのかは判断しない(人と AI が判断する)。
    """
    s = _SHAPE_WS_RE.sub("", str(text))
    if not s:
        return "blank"
    if not any(unicodedata.category(ch) in ("Lo", "Lu", "Ll", "Lt", "Nd") for ch in s):
        return "symbol"
    if _SHAPE_CODE_RE.fullmatch(str(text)) and any(ch.isdigit() for ch in s):
        return "value"
    return "text"

#: range の直下の行の分類(range-truncated の判定と、tools/count_range_overflow.py の集計で共有)
_RANGE_TOTAL_RE = re.compile(r"^\s*(合計|小計|総計|計|total|subtotal|sum)\b", re.IGNORECASE)
_RANGE_NUM_RE = re.compile(r"^[\s+\-]?[\d,]*\.?\d+(e[+\-]?\d+)?\s*$", re.IGNORECASE)
RANGE_NEXT_KINDS = ("empty", "landmark", "total", "text", "number")
#: このうち「取りこぼしの候補」として申告するもの
RANGE_TRUNCATED_KINDS = ("text", "number")


def classify_range_next(index: "SheetIndex", row: int, c0: int, c1: int,
                        mark_rows) -> tuple[str, int]:
    """数値で終わる range の次の行を分類し、(分類, 空でない行の続く数) を返す。

    列は range の列の範囲(c0〜c1)だけを見る。
      empty     何も無い
      landmark  ほかのルールの目印、またはセクションの見出しの行(mark_rows)
      total     「合計」「小計」「計」「total」「sum」などで始まるセルがある
      number    上のどれでもなく、数値のセルだけ
      text      上のどれでもなく、文字のセルがある
    続く数は text / number のときだけ数える(空行か mark_rows で止まる。上限50)。
    """
    def cells(r):
        out = []
        for c, _norm in index.rows.get(r, ()):
            if c0 <= c <= c1:
                s = to_text(index.raw[(r, c)])
                if is_valid_cell(s):
                    out.append(s)
        return out

    vals = cells(row)
    if not vals:
        return "empty", 0
    if row in mark_rows:
        return "landmark", 0
    if any(_RANGE_TOTAL_RE.match(v) for v in vals):
        return "total", 0
    kind = "number" if all(_RANGE_NUM_RE.match(v) for v in vals) else "text"
    n = 0
    while n < 50 and (row + n) not in mark_rows and cells(row + n):
        n += 1
    return kind, n


def apply_rule_at(index: SheetIndex, rule: Rule,
                  lm_row: int, lm_col: int, section_end: int, debug: bool,
                  boundary_rows: Optional[frozenset] = None,
                  notices: Optional[list] = None,
                  ) -> tuple[Optional[str], list[tuple[int, int]]]:
    """ランドマーク位置にルールを適用し (値, 読んだセル座標) を返す。

    有効な値が取れなければ (None, [...])。
    オフセットは負値も可(ランドマークより上/左)。シート範囲外は値なし扱い。

    boundary_rows: 同セクション内で「他ルールのランドマーク」が存在する行。
    MODE_RANGE の行方向 "F"(開放範囲)は、開始行より後で最初に現れる
    境界行の手前で収集を打ち切る。これがないと開放範囲がセクション末尾
    まで後続項目を吸収し、範囲が実質空でもNG2にならないバグとなる。
    明示的な数値範囲は指定どおり収集し、打ち切らない。

    notices: 渡すと、黙って通さず知らせるべきこと(ValueNotice)を追加する。
    """
    if rule.mode in (MODE_DATE, MODE_TEXT, MODE_FORMAT, MODE_FORMAT_ALT):
        r = lm_row + rule.offsets[0]
        c = lm_col + rule.offsets[1]
        if r < 1 or c < 1:
            return None, []
        raw = index.raw.get((r, c))
        if raw is None:
            return None, [(r, c)]
        kind: Optional[str] = None
        note = ""
        if rule.mode == MODE_DATE:
            value, kind, note = _date_value(raw, index.excel_1900,
                                            index.date1904)
            if value is None:
                value = ""      # 表せない値は空にする(必須なら NG2)
        elif rule.mode in (MODE_FORMAT, MODE_FORMAT_ALT):
            cell_fmt = index.fmt.get((r, c))
            if isinstance(raw, (datetime, date, dt_time, timedelta)) \
                    or is_date_format(cell_fmt):
                # 日付・時刻の書式に mode="format" = 設定の取り違え。
                # 書式は再現せず、日付の形で出す。
                kind, note = "format-date", cell_fmt or ""
            elif (not index.formats_available
                  and isinstance(raw, (int, float)) and not isinstance(raw, bool)):
                kind = "format-unavailable"
            value, fkind = format_number_ex(raw, cell_fmt)
            if kind is None and fkind is not None:
                # 書式を再現できなかった/一部だけ再現した。補足に元の書式を残す
                kind, note = fkind, cell_fmt or ""
        else:
            value = to_text(raw)
        if kind is not None and notices is not None:
            raw_s = to_text(raw)
            notices.append(ValueNotice(kind, rule.name, r, c, raw_s, value, note))
            if kind == "date-serial-1900":
                # 日付でない数値の変換でもあるので、そちらにも数える
                notices.append(ValueNotice("date-from-number", rule.name, r, c,
                                           raw_s, value, ""))
        if debug:
            logger.debug("  %s: (%d,%d)=%r", rule.name, r, c, value)
        return (value if is_valid_cell(value) else None), [(r, c)]

    if rule.mode == MODE_RANGE:
        dr0, dc0, dr1, dc1, sep, open_rows = _resolve_range_offsets(
            rule.offsets, lm_row, lm_col, section_end, index)
        c0 = max(1, lm_col + dc0)
        # 右端・下端は1に寄せない。範囲が丸ごとシートの外(左や上)に出たときに
        # 寄せると、関係のない端の列・行を値として拾ってしまう。
        c1 = lm_col + dc1
        start_row = max(1, lm_row + dr0)
        parts: list[str] = []
        cells: list[tuple[int, int]] = []
        # 範囲の下端はシートの最終行で頭打ちにする(その先に値は無い)。
        # at に巨大な数を書かれても、空の行を延々と回り続けない。
        end_row = min(lm_row + dr1, index.last_row)
        for r in range(start_row, end_row + 1):
            if (open_rows and boundary_rows and r > start_row
                    and r in boundary_rows):
                break  # 他ルールの領域に入った → 開放範囲はここまで
            row_parts: list[str] = []
            for c, _norm in index.rows.get(r, ()):
                if not (c0 <= c <= c1):
                    continue
                if (r, c) == (lm_row, lm_col):
                    # ランドマーク(ラベル)自身は値に含めない。含めると
                    # 中身が空でもラベル文字列を拾ってしまい、
                    # NG2(値なし)を検出できない。
                    continue
                s = to_text(index.raw[(r, c)])
                if is_valid_cell(s):
                    row_parts.append(s)
                    cells.append((r, c))
            if row_parts:
                parts.append("".join(row_parts))
        value = sep.join(parts) if parts else None  # 行間のみ区切る
        if (not open_rows and notices is not None and value is not None
                and lm_row + dr1 < index.last_row):
            # 終わりの行を数字で決めた範囲: 直下に明細の続きらしい行があれば
            # 取りこぼしの候補として申告する(値が採れたときだけ。値が無ければ NG)。
            # 次のセクションの見出し(section_end の次の行)も境界として扱う。
            nxt = lm_row + dr1 + 1
            marks = set(boundary_rows or ()) | {section_end + 1}
            kind, n = classify_range_next(index, nxt, c0, c1, marks)
            if kind in RANGE_TRUNCATED_KINDS:
                notices.append(ValueNotice("range-truncated", rule.name, nxt, c0,
                                           "", value, f"+{n}"))
        if value is None:
            return None, cells
        if debug:
            logger.debug("  %s: range=%r", rule.name, value)
        return value, cells

    return None, []  # 到達しない(load_profileで検証済み)


# ---------------------------------------------------------------------------
# トレース(プレビュー/テスト用の観測記録)
# ---------------------------------------------------------------------------

@dataclass
class RuleTrace:
    """1ルールの評価過程の記録。"""

    section: int
    rule: Rule
    matches: list = field(default_factory=list)        # 候補 [(r,c,値)]
    chosen: Optional[tuple] = None                     # 採用 (r,c)
    target_cells: list = field(default_factory=list)   # 参照セル [(r,c)]
    raw_value: Optional[str] = None
    cleaned_value: Optional[str] = None
    ng: Optional[str] = None
        # 必須: "NG1"(見出し不一致)/"NG2"(値なし)
        # 任意: "NG11"(見出し不一致)/"NG12"(値なし)
    notices: list = field(default_factory=list)        # [ValueNotice]


@dataclass
class SheetTrace:
    """1シートの抽出過程の完全な記録。"""

    sheet: str = ""
    ranges: list = field(default_factory=list)
    rule_traces: list = field(default_factory=list)
    unused: dict = field(default_factory=dict)     # sec -> [(r,c,値)]
    conditions: list = field(default_factory=list)
        # [CondOutcome] — when の判定結果。プレビューで「条件が成立したか」
        # 「引き金が読めていたか」を示すために使う。
    ignored: dict = field(default_factory=dict)    # sec -> [(r,c,値)]
    rescued: frozenset = frozenset()
        # 見出しが見つからず、scan_missing_sections で範囲を割り当てられた
        # セクション番号。範囲が空でなくても「見出しは未検出」である。

    @property
    def has_ng(self) -> bool:
        """必須項目のNG(NG1/NG2)が1件でもあるか。

        任意項目のNG(NG11/NG12)は含めない。「NGシートのみ」の
        プレビュー生成は、必須NGのあるシートだけを対象にするため。
        """
        return any(t.ng in ("NG1", "NG2")
                   for t in self.rule_traces if t.rule.required)

    @property
    def has_optional_ng(self) -> bool:
        """任意項目のNG(NG11/NG12)があるか。"""
        return any(t.ng in ("NG11", "NG12") for t in self.rule_traces)

    @property
    def has_unused(self) -> bool:
        """どのルールにも拾われず ignore_words にも該当しない余りセルがあるか。

        設定の取りこぼし(拾うべき項目の見落とし)候補。NGとは独立なので、
        「NGは無いが未使用セルは在る」シートもある ―― プレビューを
        UNUSED基準で絞り込むために使う。
        """
        return any(cells for cells in self.unused.values())

    @property
    def has_notices(self) -> bool:
        """値の申告(ValueNotice)が1件でもあるか。NG とは独立。"""
        return any(getattr(t, "notices", None) for t in self.rule_traces)

# ---------------------------------------------------------------------------
# シート抽出
# ---------------------------------------------------------------------------

@dataclass
class NgRecord:
    """非検出項目1件。

    ng_type:
        必須項目 … NG1(見出し不一致)/ NG2(値が空・無効)
        任意項目 … NG11(見出し不一致)/ NG12(値が空・無効)
    source:
        元のファイル名。複数ブックをまとめた結果(--merge)だけに入り、
        1ブックずつの結果では空。
    """

    sheet: str
    section: str
    name: str
    ng_type: str
    pattern: str
    required: bool
    source: str = ""


@dataclass
class ExtractOptions:
    """出力の挙動オプション。"""

    debug: bool = False
    ng_placeholders: bool = True   # False: NG1/NG2を本体CSVの値列に入れない
    collect_stats: bool = True     # 分析用集計(ルール別・余りセル・類型)
        # を採るか。候補数は既存の走査に相乗りするので追加コストは
        # ほぼ無いが、大量シートで集計のメモリを削りたいときは False。
    clean_values: bool = True      # 図番表記等のクリーンアップ


@dataclass
class _Outcome:
    """1ルールの評価結果(出力前の中間表現)。

    条件付き必須の解決には全ルールの値が必要なため、評価と出力を分離する。
    """

    section: int
    sec_name: str
    rule: Rule
    value: Optional[str]
    landmark_hit: bool
    trace: Optional["RuleTrace"]


class CondOutcome(NamedTuple):
    """条件(when)1件の判定結果。プレビューで「なぜ必須にならないか」を示す。

    trigger_value が None は「引き金ルールが非検出」を意味し、この場合
    条件は不成立(=任意)に倒れる。設定は正しいのに必須にならない、という
    分かりにくい状況の主因なので、区別して表示できるようにしておく。
    """
    name: str                 # 条件名
    rule: str                 # 引き金ルールの name
    trigger_value: "Optional[str]"   # 引き金の採用値(None=非検出)
    holds: bool               # 成立したか
    test: str                 # 条件式の説明(equals "a" など)
    members: tuple = ()       # 合成条件が参照する条件名(内訳表示用)

    @property
    def is_composite(self) -> bool:
        return bool(self.members)

    @property
    def trigger_missing(self) -> bool:
        # 合成条件に「引き金」は無いので、欠落扱いにしない
        return (not self.is_composite) and self.trigger_value is None


def evaluate_conditions(profile: Profile,
                        values_by_name: dict) -> "list[CondOutcome]":
    """全条件を評価して結果一覧を返す(表示用・純関数)。"""
    out: list[CondOutcome] = []
    results = evaluate_condition_results(profile, values_by_name)
    for name in sorted(profile.conditions):
        c = profile.conditions[name]
        if c.is_composite:
            # 合成条件は引き金を1つに定められない。代わりに構成を test に
            # 出し、内訳は members で辿れるようにする。
            parts = [f"{k} {list(getattr(c, k))!r}"
                     for k in COMPOSE_KEYS if getattr(c, k)]
            out.append(CondOutcome(name, "", "", results.get(name, False),
                                   " かつ ".join(parts),
                                   members=tuple(
                                       ref for k in COMPOSE_KEYS
                                       for ref in getattr(c, k))))
            continue
        v = values_by_name.get(c.rule)
        if c.equals is not None:
            test = f"equals {c.equals!r}"
        elif c.in_:
            test = f"in {list(c.in_)!r}"
        elif c.matches is not None:
            test = f"matches {c.matches.pattern!r}"
        else:
            test = "?"
        out.append(CondOutcome(name, c.rule, v, results.get(name, False),
                               test))
    return out


def evaluate_condition_results(profile: Profile,
                               values_by_name: dict) -> "dict[str, bool]":
    """全条件を評価して {条件名: 成立したか} を返す。

    評価は profile.cond_order(依存の浅い順)に沿って前から行う。合成条件が
    参照する条件は必ず先に確定しているので、再帰呼び出しをしない ――
    深い入れ子でもスタックを消費せず、循環は読み込み時に排除済み。
    """
    results: dict[str, bool] = {}
    order = profile.cond_order or tuple(sorted(profile.conditions))
    for name in order:
        cond = profile.conditions.get(name)
        if cond is None:
            continue
        results[name] = (cond.holds_composite(results) if cond.is_composite
                         else cond.holds(values_by_name.get(cond.rule)))
    return results


def resolve_required(rule: Rule, profile: Profile,
                     values_by_name: dict[str, str],
                     results: "Optional[dict[str, bool]]" = None) -> bool:
    """このルールが「必須」として扱われるかを解決する。

    required が真偽値ならそのまま。条件名(文字列)なら、対応する
    [<プロファイル>.when.<名前>] の条件を評価する。参照先が非検出なら
    条件は不成立(=必須でない)。

    results: 事前に評価済みの条件結果。1シート分の全ルールで使い回すため、
        呼び出し側が evaluate_condition_results() の戻り値を渡す
        (省略時はその場で評価する)。
    """
    cond_name = rule.conditional
    if cond_name is None:
        return bool(rule.required)
    cond = profile.conditions.get(cond_name)
    if cond is None:                 # load_profile で検証済み(防御的)
        return False
    if results is None:
        results = evaluate_condition_results(profile, values_by_name)
    return results.get(cond_name, False)


def _emit_outcomes(sheet_name: str, profile: Profile, opt: ExtractOptions,
                   outcomes: list[_Outcome], values_by_name: dict[str, str],
                   unused_by_section: dict[int, list[str]],
                   section_label: dict[int, str], n_sections: int,
                   ) -> tuple[list[str], list[NgRecord]]:
    """評価結果から本体CSVの行・NGレコードを生成する。

    ここで条件付き必須(required = "<条件名>")を解決する。全ルールの値が
    出揃った後なので、条件の参照先が別セクションにあっても正しく判定できる。

    列は結果に関わらず「1ルール=1列」を維持する(非検出でも空欄/NGマーカー
    を必ず出す)。これを崩すとシートごとに列数が変わりCSVがずれる。

    未使用セル(どのルールにも採用されず ignore_words にも該当しない値)は
    NGレコードに ng_type="UNUSED" として1件ずつ加える(_ng.csvへ出力される)。
    """
    out_row: list[str] = [sheet_name]
    ngs: list[NgRecord] = []
    # 条件は1シートにつき1度だけ評価し、全ルールで使い回す
    cond_results = (evaluate_condition_results(profile, values_by_name)
                    if profile.conditions else {})
    # カバレッジ集計。allow_empty で空を許容した項目は N/A として数えない。
    req_total = req_filled = opt_total = opt_filled = unused_cnt = 0

    by_section: dict[int, list[_Outcome]] = {}
    for oc in outcomes:
        by_section.setdefault(oc.section, []).append(oc)

    for sec in range(n_sections):
        sec_values: list[str] = []
        ng1_names: list[str] = []
        sec_name = section_label.get(sec, str(sec))

        for oc in by_section.get(sec, []):
            rule = oc.rule
            required = resolve_required(rule, profile, values_by_name,
                                        cond_results)

            if not rule.output:
                # 消化専用ルール: 列を作らず、カバレッジにも数えない
                # (取り込む値ではないため)。セルの「使用済み」化は既に
                # 抽出側で済んでおり、UNUSED として報告されなくなる。
                # required = true と明示された場合だけ、存在の主張が
                # 破れたことを _ng.csv に記録する(本体CSVには出さない)。
                if oc.value is None and required:
                    ng_code = "NG2" if oc.landmark_hit else "NG1"
                    if oc.trace is not None:
                        oc.trace.ng = ng_code
                    ngs.append(NgRecord(sheet_name, oc.sec_name, rule.name,
                                        ng_code, rule.pattern, True))
                continue

            filled = oc.value is not None
            if not filled and oc.landmark_hit and rule.allow_empty:
                pass                                  # N/A: 集計しない
            elif required:
                req_total += 1
                req_filled += 1 if filled else 0
            else:
                opt_total += 1
                opt_filled += 1 if filled else 0

            if oc.value is not None:
                sec_values.append(oc.value)
                continue

            if oc.landmark_hit and rule.allow_empty:
                # ランドマークは一致したが値セルが空。allow_empty により
                # 許容する ―― 空欄を出して NG(NG2/NG12)は立てない。
                # 「1ルール=1列」の矩形性は空欄で維持される。
                if oc.trace is not None:
                    oc.trace.ng = None      # 明示: NGではない
                sec_values.append("")
                continue

            if oc.landmark_hit:
                # 値なし。必須=NG2 / 任意=NG12
                ng_code = "NG2" if required else "NG12"
            else:
                # 見出し不一致。必須=NG1 / 任意=NG11
                ng_code = "NG1" if required else "NG11"
                if required:
                    ng1_names.append(rule.name)

            if oc.trace is not None:
                oc.trace.ng = ng_code
            marker = (ng_code if required and opt.ng_placeholders else "")
            sec_values.append(marker)
            ngs.append(NgRecord(sheet_name, oc.sec_name, rule.name, ng_code,
                                rule.pattern, required))

        # 未使用セルを NGレコード(UNUSED)として1件ずつ記録する。
        # 項目名・検索パターン・必須は無い(未使用は「余った値」なので)。
        sec_unused = unused_by_section.get(sec, [])
        unused_cnt += len(sec_unused)
        for value in sec_unused:
            ngs.append(NgRecord(sheet_name, sec_name, "", "UNUSED",
                                value, False))

        out_row.extend(sec_values)
        out_row.append("/".join(ng1_names))
        out_row.append("/".join(unused_by_section.get(sec, [])))

    # 条件の判定を1シート分記録しておく(実行全体で成立率に集計する)
    conds = tuple((c.name, c.holds, c.trigger_missing)
                  for c in evaluate_conditions(profile, values_by_name)) \
        if profile.conditions else ()
    stat = SheetStat(req_total, req_filled, opt_total, opt_filled, unused_cnt,
                     conds)
    return out_row, ngs, stat


def extract_sheet(sheet_name: str, index: SheetIndex, profile: Profile,
                  opt: ExtractOptions, trace: Optional[SheetTrace] = None,
                  stats: "Optional[RunStats]" = None,
                  ) -> tuple[list[str], list[NgRecord], "SheetStat"]:
    """1シートを処理する。

    stats: 渡すと分析用の集計(ルール別の当たり率・候補数・採用値、余りセルの
        位置、シートの欠落類型)をその場で加算する。合算可能な入れ物なので、
        並列時はワーカーごとに持たせて後で merge すればよい。

    Returns:
        (本体CSV1行分の値リスト, NGレコード, カバレッジ集計)
    """
    ranges, rescued = _section_layout(index, profile)
    n_sections = min(len(ranges), len(profile.rules))
    if trace is not None:
        trace.sheet = sheet_name
        trace.ranges = ranges
        trace.rescued = rescued

    # 集計先をシートごとに1度だけ解決しておく(毎ルールの辞書引きを避ける)
    slots = stats.slots_for(profile) if stats is not None else None

    outcomes: list[_Outcome] = []
    sheet_notices: list[ValueNotice] = []   # 値の申告(ValueNotice)
    values_by_name: dict[str, str] = {}     # 条件判定用(ルール名 → 採用値)
    unused_by_section: dict[int, list[str]] = {}
    missing_names: list[str] = []           # 値が取れなかったルール(類型判定用)

    # 見出しが取れたセクションを先に、救済されたセクション
    # (scan_missing_sections で隣と重なる範囲を割り当てたもの)を後に評価
    # する。救済側は「他セクションが既に使ったセル」を候補からも値からも
    # 外す ―― 範囲が重なる以上、これをしないと隣のセクションの値を取って
    # しまう(同じ見出しが両方にあると、先に出てくる隣の値が採用される)。
    # 救済が無いシートでは順序も結果も従来と変わらない。
    sec_order = ([s for s in range(n_sections) if s not in rescued]
                 + [s for s in range(n_sections) if s in rescued])
    used_by_sec: dict[int, set] = {}
    taken: set[tuple[int, int]] = set()     # 評価済みセクションが使ったセル

    for sec in sec_order:
        r0, r1 = ranges[sec]
        sec_name = (profile.section_names[sec]
                    if sec < len(profile.section_names) else str(sec))
        used_cells: set[tuple[int, int]] = set()  # 採用したセル座標
        used_by_sec[sec] = used_cells
        # 救済されたセクションだけ、他セクションが使ったセルを避ける
        avoid = frozenset(taken) if sec in rescued else frozenset()

        def _cells(r0=r0, r1=r1, avoid=avoid):
            """このセクションで候補になりうるセル。"""
            if not avoid:
                return index.iter_range(r0, r1)
            return ((r, c, v) for r, c, v in index.iter_range(r0, r1)
                    if (r, c) not in avoid)

        # 各ルールのランドマークが存在する行(開放範囲の打ち切り判定用)。
        # ルールごとに「自分以外のルール」の行集合を使う。
        lm_rows_by_rule: list[set[int]] = [set() for _ in profile.rules[sec]]
        # 候補数(ランドマークに一致したセルの個数)はこの走査に相乗りさせる。
        # ここは境界行の判定のため元々「全セル × 全ルール」で正規表現を
        # 回している場所なので、整数を増やすだけで済み走査は増えない。
        cand_n = [0] * len(profile.rules[sec])
        for r, c, v in _cells():
            for j, rl in enumerate(profile.rules[sec]):
                if rl.regex.match(v):
                    lm_rows_by_rule[j].add(r)
                    cand_n[j] += 1

        for rule_i, rule in enumerate(profile.rules[sec]):
            boundary_rows = frozenset(
                row for j, rows in enumerate(lm_rows_by_rule)
                if j != rule_i for row in rows)
            found_n = 0
            landmark_hit = False
            value: Optional[str] = None
            need = rule.occurrence
            hit_cell: Optional[tuple[int, int]] = None  # 採用対象のランド
                # マーク位置(値が空でも allow_empty なら「使った」と扱う)
            rt = (RuleTrace(section=sec, rule=rule)
                  if trace is not None else None)

            def _try(r: int, c: int) -> bool:
                """ランドマーク候補1件から値を取り出し、採れたら確定する。

                戻り値: 値が採れたか。採れなかった場合、呼び出し側は次の
                候補へ進む(occ が指す位置から先を順に試す従来の挙動)。
                """
                nonlocal value, hit_cell
                if hit_cell is None:
                    hit_cell = (r, c)   # occ が指す位置に到達した最初の候補
                found: list = []
                got, tcells = apply_rule_at(index, rule, r, c, r1,
                                            opt.debug,
                                            boundary_rows=boundary_rows,
                                            notices=found)
                if found:
                    sheet_notices.extend(found)
                    if rt is not None:
                        rt.notices.extend(found)
                if got is not None and avoid and any(tc in avoid
                                                     for tc in tcells):
                    got = None      # 他セクションが使った値セルは取らない
                if got is not None:
                    value = got
                    used_cells.add((r, c))          # ランドマーク自身
                    used_cells.update(tcells)       # 値を読んだセル
                    if rt is not None:
                        rt.chosen = (r, c)
                        rt.target_cells = tcells
                        rt.raw_value = got
                    return True
                if rt is not None:
                    rt.target_cells.extend(tcells)
                return False

            if need < 0:
                # occ が負のときは末尾から数える(-1=最後の一致)。
                # 何個あるか分からないと末尾から数えられないので、候補を
                # 一旦すべて集めてから、指定位置→手前へと試す。
                cands = [(r, c, v) for r, c, v in _cells()
                         if rule.regex.match(v)]
                if rt is not None:
                    rt.matches.extend(cands)
                landmark_hit = bool(cands)
                start = len(cands) + need       # -1 → 最後の要素
                for i in range(start, -1, -1):
                    if value is not None:
                        # 採用済み。トレース時は break せず候補の収集を
                        # 続けるが、値を上書きしてはいけない(正の occ 側の
                        # `if value is not None: continue` と対称)。
                        break
                    r, c, _v = cands[i]
                    _try(r, c)
            else:
                for r, c, v in _cells():
                    if not rule.regex.match(v):
                        continue
                    if rt is not None:
                        rt.matches.append((r, c, v))
                    if value is not None:
                        continue  # トレース時: 採用後も候補の収集だけ続ける
                    landmark_hit = True
                    found_n += 1
                    if found_n < need:
                        continue
                    if _try(r, c) and rt is None:
                        break

            # allow_empty: ランドマークは在ったが値が空。ランドマーク自身の
            # セルを「使用済み」に加え、余りセル(UNUSED)として報告しない。
            # これで見出しは存在するが空欄が正常な項目を、NG も UNUSED も
            # 出さずに扱える(本体CSVは空欄、_ng.csv には何も出ない)。
            if value is None and rule.allow_empty and hit_cell is not None:
                used_cells.add(hit_cell)

            if rt is not None:
                trace.rule_traces.append(rt)

            # --- 評価結果を記録(出力はシート全体の評価後に行う)---------
            # 条件付き必須(required = "<条件名>")は、参照先ルールが別の
            # セクションにある場合もあるため、全ルールの値が出揃うまで
            # NG種別を確定できない。ここでは結果だけ記録し、後段の
            # _emit_outcomes() で必須/任意を解決して列とNGを生成する。
            if value is not None and opt.clean_values \
                    and rule.mode != MODE_RANGE:
                value = clean_value(value, profile.value_replacements,
                                    profile.cleanup_steps)
            if value is not None and rt is not None:
                rt.cleaned_value = value
            outcomes.append(_Outcome(
                section=sec, sec_name=sec_name, rule=rule, value=value,
                landmark_hit=landmark_hit, trace=rt))
            if slots is not None:
                slots[sec][rule_i].observe(sheet_name, cand_n[rule_i],
                                           landmark_hit, value)

        taken |= used_cells

    # 評価順を変えても、以降はセクション番号順で扱う(出力・条件判定・
    # トレースの並びを従来と同じに保つ)。sort は安定なので、セクション内の
    # ルール順は変わらない。
    outcomes.sort(key=lambda oc: oc.section)
    if trace is not None:
        trace.rule_traces.sort(key=lambda t: t.section)
    for oc in outcomes:
        if oc.value is not None:
            values_by_name.setdefault(oc.rule.name, oc.value)
        else:
            missing_names.append(oc.rule.name)

    # --- 余りセル(UNUSED)の判定 -----------------------------------------
    # 全セクションの評価が済んでから行う。救済されたセクションがあるときは
    # 範囲が重なるので、(1) 使用済みかどうかはシート全体で見る ―― 救済側が
    # 使ったセルを、元のセクションが余りとして報告しないように。(2) 救済
    # されたセクション自身は余りを数えない ―― その範囲の行は必ず見出しの
    # 取れたセクション(または先頭の0番)に属しており、そちらで1度だけ数える。
    for sec in range(n_sections):
        r0, r1 = ranges[sec]
        if sec in rescued:
            unused_by_section[sec] = []
            if trace is not None:
                trace.unused[sec] = []
                trace.ignored[sec] = []
            continue
        used_cells = taken if rescued else used_by_sec[sec]
        ignore = (profile.ignore_words[sec]
                  if sec < len(profile.ignore_words) else set())
        # 未使用判定は座標ベースで行う。値の文字列一致で判定すると、
        # 正規化(全角→半角など)で採用値とセル値が食い違い、採用済みの
        # セルが未使用と誤判定される(プレビューで値セルが黄色くなる不具合)。
        def _is_unused(r, c, v):
            # セクション見出しセルは構造上のマーカーなので未使用に数えない
            key = v.strip()
            if header_key(v, profile.header_match) in profile.header_to_section:
                return False
            return (r, c) not in used_cells and key not in ignore
        # 余りセルは1度の内包表記で座標つきに集める。明示ループより速く、
        # かつ集計・トレースの双方でこの結果を使い回せる(以前はトレース時に
        # 同じ走査を2回余分に回していた)。座標のタプルを作るのは「余った
        # セル」の分だけなので、全セル数には比例しない。
        unused_cells = [(r, c, v) for r, c, v in index.iter_range(r0, r1)
                        if _is_unused(r, c, v)]
        unused = [t[2] for t in unused_cells]
        if stats is not None:
            for r, c, v in unused_cells:
                stats.add_unused(r, c, v, index)
        if trace is not None:
            trace.unused[sec] = unused_cells
            trace.ignored[sec] = [(r, c, v)
                                  for r, c, v in index.iter_range(r0, r1)
                                  if v.strip() in ignore]

        unused_by_section[sec] = list(dict.fromkeys(unused))

    # --- 全ルール評価後: 条件付き必須を解決し、列とNGを生成する -----------
    section_label = {i: (profile.section_names[i]
                         if i < len(profile.section_names) else str(i))
                     for i in range(n_sections)}
    if stats is not None:
        # 「値が取れなかったルール名の並び」をシートの類型とする。必須/任意の
        # 解決前なので条件の成否に左右されず、様式そのものの違いが出る。
        stats.add_signature(sheet_name, tuple(sorted(set(missing_names))))

    if trace is not None and profile.conditions:
        # when の判定結果を残す(プレビューで理由を示すため)。
        # 全ルール評価後なので、条件解決と同じ土台の値で評価できる。
        trace.conditions = evaluate_conditions(profile, values_by_name)

    out_row, ngs, stat = _emit_outcomes(
        sheet_name, profile, opt, outcomes, values_by_name,
        unused_by_section, section_label, n_sections)
    if sheet_notices:
        stat = stat._replace(
            notices=tuple((n.kind, n.rule) for n in sheet_notices))
    if index.outside is not None:
        stat = stat._replace(outside=index.outside)
    return out_row, ngs, stat


# ---------------------------------------------------------------------------
# 実行
# ---------------------------------------------------------------------------

@dataclass
class RunResult:
    csv_path: Path
    ng_path: Path
    sheets_done: int
    sheets_skipped: int
    ng_count: int
    elapsed_sec: float
    ng_sheets: list = field(default_factory=list)
        # 必須NG(NG1/NG2)のあったシート名。任意NGのみのシートは含まない。
    ngs: list = field(default_factory=list)        # NG明細(ダッシュボード用)
    coverage: "Optional[Coverage]" = None          # カバレッジ指標
    stats: "Optional[RunStats]" = None             # 分析用集計
    profile: "Optional[Profile]" = None            # 使ったプロファイル
    notice_sheets: list = field(default_factory=list)  # 値の申告のあったシート
    skipped_sheets: list = field(default_factory=list)  # skip_sheets で除外したシート名
    outside_limits: list = field(default_factory=list)  # [OutsideCells]


class CondStat(NamedTuple):
    """条件(when)1件の、実行全体での成立状況。

    「参照はされているが実データで一度も成立していない」条件は、設定が
    実態と合っていない(=陳腐化した)可能性が高い。逆に「引き金が非検出の
    シートが多い」なら、条件ではなく引き金ルールの方に問題がある。
    """
    name: str
    holds: int              # 成立したシート数
    fails: int              # 不成立(引き金は読めた)シート数
    missing: int            # 引き金が非検出だったシート数

    @property
    def total(self) -> int:
        return self.holds + self.fails + self.missing

    def hold_rate(self) -> float:
        return self.holds / self.total if self.total else 0.0


def _ordered_notices(counts: dict) -> tuple:
    """{(種別, ルール名): 件数} を、種別の並び順 → ルール名の順のタプルにする。"""
    order = {k: i for i, k in enumerate(NOTICE_KINDS)}
    return tuple((k, rname, n) for (k, rname), n in sorted(
        counts.items(), key=lambda kv: (order.get(kv[0][0], 99), kv[0][1])))


class SheetStat(NamedTuple):
    """1シート分のカバレッジ集計(内部用)。

    allow_empty で空を許容した項目は「対象外(N/A)」として分母にも分子にも
    数えない。UNUSED は失敗ではなく取りこぼし候補なので別枠で数える。
    """
    req_total: int      # そのシートで必須だった項目数(条件付きは成立時のみ)
    req_filled: int     # うち値が取れた数
    opt_total: int      # 任意項目数
    opt_filled: int     # うち値が取れた数
    unused: int         # 余りセル(UNUSED)件数
    conds: tuple = ()   # ((条件名, 成立か, 引き金欠落か), ...)
    notices: tuple = ()  # ((申告の種別, ルール名), ...) — ValueNotice の要約
    outside: Optional[OutsideCells] = None  # 上限の外で読まなかった値


@dataclass
class Coverage:
    """抽出のカバレッジ指標。1つの数字だと誤解を生むため複数を持つ。

    - clean_rate:  NG1/NG2 が1件も無いシートの割合(=完璧に通ったシート)
    - fill_rate:   必須項目セルのうち値が取れた割合(取りこぼしの深さ)
                   include_optional=True で任意項目も分母・分子に含める。
    任意(NG11/NG12)と UNUSED は既定で除外する。条件付き必須は各シートで
    条件が成立したときだけ必須として数える(per-sheet 解決後)。
    """
    sheets_total: int
    sheets_clean: int
    req_total: int
    req_filled: int
    opt_total: int
    opt_filled: int
    unused: int
    conditions: tuple = ()      # (CondStat, ...) — 条件ごとの成立状況
    notices: tuple = ()         # ((種別, ルール名, 件数), ...) — 値の申告

    def clean_rate(self) -> float:
        return self.sheets_clean / self.sheets_total if self.sheets_total else 1.0

    def fill_rate(self, include_optional: bool = False) -> float:
        num = self.req_filled + (self.opt_filled if include_optional else 0)
        den = self.req_total + (self.opt_total if include_optional else 0)
        return num / den if den else 1.0

    @staticmethod
    def merged(parts: "Iterable[tuple[str, Coverage]]"
               ) -> "Optional[Coverage]":
        """(プロファイル名, Coverage) の列を1つに合算する。空なら None。

        合算を項目と同じ場所に置くのは、項目を足したときに合算を直し忘れると、
        画面からその情報が黙って消えるため。

        条件の名前はプロファイルごとに付ける。違うプロファイルの同じ名前の
        条件を足すと、片方が一度も成立していなくても隠れてしまう。2種類以上
        あるときだけ「[プロファイル] 条件」と区別して並べる。
        """
        parts = list(parts)
        if not parts:
            return None
        many = len({label for label, _ in parts}) > 1
        conds: dict = {}
        notices: dict = {}
        for label, cov in parts:
            for c in cov.conditions:
                name = f"[{label}] {c.name}" if many else c.name
                h, f, m = conds.get(name, (0, 0, 0))
                conds[name] = (h + c.holds, f + c.fails, m + c.missing)
            for kind, rule, n in cov.notices:
                notices[(kind, rule)] = notices.get((kind, rule), 0) + n
        sums = {name: sum(getattr(cov, name) for _, cov in parts)
                for name in ("sheets_total", "sheets_clean", "req_total",
                             "req_filled", "opt_total", "opt_filled",
                             "unused")}
        return Coverage(
            **sums,
            conditions=tuple(CondStat(n, *conds[n]) for n in sorted(conds)),
            notices=_ordered_notices(notices))

    @staticmethod
    def from_stats(stats: "list[SheetStat]", sheets_total: int,
                   sheets_clean: int) -> "Coverage":
        agg: dict = {}
        for st in stats:
            for name, holds, missing in st.conds:
                h, f, m = agg.get(name, (0, 0, 0))
                if missing:
                    m += 1
                elif holds:
                    h += 1
                else:
                    f += 1
                agg[name] = (h, f, m)
        conds = tuple(CondStat(n, *agg[n]) for n in sorted(agg))
        counts: dict = {}
        for st in stats:
            for key in st.notices:
                counts[key] = counts.get(key, 0) + 1
        notices = _ordered_notices(counts)
        return Coverage(
            sheets_total=sheets_total,
            sheets_clean=sheets_clean,
            req_total=sum(s.req_total for s in stats),
            req_filled=sum(s.req_filled for s in stats),
            opt_total=sum(s.opt_total for s in stats),
            opt_filled=sum(s.opt_filled for s in stats),
            unused=sum(s.unused for s in stats),
            conditions=conds,
            notices=notices)


@dataclass
class WorkbookResult:
    """extract_workbook() の戻り値。ファイルI/Oを伴わない純粋なデータ。

    ライブラリとして組み込む場合はこちらを使う。CSVにしたければ
    save_csv()/save_ng_csv() を呼ぶか、rows を
    そのまま pandas / polars / DB へ渡せばよい。
    """

    profile: Profile
    header_rows: tuple[list[str], list[str]]   # (大項目名の行, 列名の行)。CSVに書くのは列名の行だけ
    rows: list[list[str]]                      # シートごとの抽出結果
    ngs: list[NgRecord]                        # 非検出項目の明細
    sheets_skipped: int
    ng_sheets: list[str]
    elapsed_sec: float
    coverage: Optional[Coverage] = None        # カバレッジ指標(集計値)
    stats: "Optional[RunStats]" = None
        # 分析用集計(ルール別の当たり率・候補数・採用値、余りセルの位置、
        # シートの欠落類型)。ExtractOptions(collect_stats=False) で None。
    notice_sheets: list = field(default_factory=list)
        # 値の申告(ValueNotice)があったシート(処理順)。NG とは独立。
        # プレビューを「申告のあるシートだけ」に絞るとき、全シートを
        # 走査し直さずに済む。
    skipped_sheets: list = field(default_factory=list)
        # skip_sheets に当たって処理しなかったシート名(ブックの並び順)。
    outside_limits: list = field(default_factory=list)
        # max_row / max_col の外に値があったシート([OutsideCells]、処理順)。

    @property
    def sheets_done(self) -> int:
        return len(self.rows)


class _WorkerLogCapture(logging.Handler):
    """ワーカープロセス内のログを溜めて、結果と一緒に親へ返すためのハンドラ。

    ログのハンドラはプロセスを越えないので、ワーカーが出した警告は
    そのままでは親(GUIのログ欄・CLIの画面)に届かない。並列になる大きな
    ブックでだけ、日付書式の警告などが黙って消えていた。
    """

    def __init__(self):
        super().__init__(level=logging.WARNING)
        self.records: list[tuple[int, str]] = []

    def emit(self, record: logging.LogRecord) -> None:
        self.records.append((record.levelno, record.getMessage()))


def _capture_worker_logs() -> _WorkerLogCapture:
    """このワーカーのログ出力先を、溜めるだけのハンドラに付け替える。

    fork で起動したワーカーは親のハンドラを引き継いでいるので、外さないと
    同じ警告が「ワーカーの直接出力」と「親の再出力」で二重に出る。
    ワーカーは抽出専用のプロセスなので、付け替えたままで構わない。
    """
    capture = _WorkerLogCapture()
    logger.handlers[:] = [capture]
    logger.propagate = False
    return capture


def _extract_chunk(excel_path, profile, sheet_names,
                   opt) -> tuple[list, list, list, "Optional[RunStats]", list]:
    """シートのまとまりを1プロセスで抽出する(並列ワーカー)。

    ブックとプロファイルを1度だけ開き、担当シートを順に処理する。
    プロファイルは親のものをそのまま受け取る。ここで TOML を読み直すと、
    Python から書き換えて渡した設定が、並列のときだけ黙って無視される。
    戻り値: (rows, ngs, stats, run_stats, logs)。logs は抽出中に出た
    警告以上のログ [(レベル, 文言), ...] で、親プロセスが出し直す。
    """
    capture = _capture_worker_logs()
    reader = WorkbookReader(excel_path,
                            need_formats=profile.uses_format_mode,
                            normalizer=profile.normalizer,
                            **profile.read_limits)
    rows, ngs, stats = [], [], []
    # ワーカーごとに集計を持ち、親プロセスで merge する(dict/Counterのみで
    # ピクル可能)。
    run_stats = RunStats() if opt.collect_stats else None
    for name in sheet_names:
        index = reader.sheet_index(name)
        row, sheet_ngs, stat = extract_sheet(name, index, profile, opt,
                                            stats=run_stats)
        rows.append(row)
        ngs.extend(sheet_ngs)
        stats.append(stat)
    return rows, ngs, stats, run_stats, capture.records


def _extract_chunk_star(args):
    return _extract_chunk(*args)


def _sheet_chunks(seq, n):
    """seq を最大 n 個のほぼ均等なチャンクへ分割(順序保存)。"""
    n = max(1, min(n, len(seq)))
    size, extra = divmod(len(seq), n)
    out, i = [], 0
    for k in range(n):
        step = size + (1 if k < extra else 0)
        if step:
            out.append(seq[i:i + step])
            i += step
    return out


def extract_workbook(
    excel_path: str | Path,
    profile: Profile | str,
    toml_path: str | Path | None = None,
    options: Optional[ExtractOptions] = None,
    progress: Optional[Callable[[int, int, str], None]] = None,
    workers: Optional[int] = None,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> WorkbookResult:
    """Excelブック1冊を抽出し、結果をデータとして返す(ファイル出力なし)。

    Args:
        excel_path: 入力ブック(.xlsx / .xlsm)
        profile:    Profile オブジェクト、またはプロファイル名。
                    名前で渡す場合は toml_path が必要。
        options:    抽出オプション(省略時は既定値)
        progress:   進捗コールバック (処理済シート数, 全シート数, シート名)。
                    並列時もチャンク完了ごとに呼ばれる。
        workers:    並列プロセス数。None なら自動(シート数とCPUから決定)、
                    1 なら逐次。並列でも出力はシート順で決定論的。

    Example:
        >>> import chozu
        >>> result = chozu.extract_workbook("基準書.xlsx", "SPEC",
        ...                                 toml_path="設定.toml")
        >>> result.rows[0]          # 1シート目の抽出値
        >>> len(result.ngs)         # 非検出項目の件数

    should_cancel: 中止を問い合わせる関数。True を返すと Cancelled を送出
        して処理を打ち切る。逐次実行では1シートごと、並列実行ではチャンク
        完了ごとに確認する(処理中のシートを強制停止はしない ―― 中途半端な
        結果を作らないため、区切りの良い所で止める)。
    """
    if isinstance(profile, str):
        if toml_path is None:
            raise TypeError(tr("プロファイルを名前で指定する場合は toml_path が必要です"))
        profile = load_profile(toml_path, profile)
    opt = options or ExtractOptions()
    t0 = time.perf_counter()

    reader = WorkbookReader(excel_path,
                            need_formats=profile.uses_format_mode,
                            normalizer=profile.normalizer,
                            **profile.read_limits)
    sheet_names = [s for s in reader.sheet_names
                   if s not in profile.skip_sheets]
    skipped_sheets = [s for s in reader.sheet_names
                      if s in profile.skip_sheets]

    # 並列数の自動決定。シートが少なければ逐次(プロセス起動コスト回避)。
    if workers is None:
        cpu = os.cpu_count() or 1
        workers = max(1, min(cpu, len(sheet_names) // 32)) if sheet_names else 1

    rows: list[list[str]] = []
    all_ngs: list[NgRecord] = []
    ng_sheets: list[str] = []
    notice_sheets: list[str] = []
    outside: list[OutsideCells] = []
    stats: list[SheetStat] = []
    run_stats = RunStats() if opt.collect_stats else None

    def _account(name, row, sheet_ngs, stat=None):
        rows.append(row)
        all_ngs.extend(sheet_ngs)
        if stat is not None:
            stats.append(stat)
        if sheet_ngs and any(n.ng_type in ("NG1", "NG2") for n in sheet_ngs):
            ng_sheets.append(name)
        if stat is not None and stat.notices:
            notice_sheets.append(name)
        if stat is not None and stat.outside is not None:
            outside.append(stat.outside)

    if workers <= 1 or len(sheet_names) < 64:
        # 逐次: reader を1度だけ使い全シート処理
        for i, name in enumerate(sheet_names, start=1):
            if should_cancel is not None and should_cancel():
                raise Cancelled(tr("中止しました({v}/{v2}シート処理済み)",
                                   v=i - 1,
                                   v2=len(sheet_names)))
            index = reader.sheet_index(name)
            row, sheet_ngs, stat = extract_sheet(name, index, profile, opt,
                                                 stats=run_stats)
            _account(name, row, sheet_ngs, stat)
            if progress:
                progress(i, len(sheet_names), name)
    else:
        # 並列: シートをチャンク分割。各プロセスがブックを1度開いて担当分を
        # 処理。結果はチャンク順に連結するのでシート順(=決定論)を保つ。
        # チャンクはワーカー数より多めに刻む。ワーカー数と同数(=巨大な
        # チャンク)にすると、最初の結果が返るまで進捗が一切更新されず
        # プログレスバーが止まって見える。細かく刻めば結果が順次戻り、
        # 進捗が滑らかに進む(かつ処理の偏りも均される)。
        # ex.map は投入順に結果を返すのでシート順(=決定論)は保たれる。
        n_chunks = min(len(sheet_names), max(workers * 8, workers))
        chunks = _sheet_chunks(sheet_names, n_chunks)
        args = [(str(excel_path), profile, ch, opt) for ch in chunks]
        done = 0
        from concurrent.futures import ProcessPoolExecutor
        relayed_logs: set[tuple[int, str]] = set()
        with ProcessPoolExecutor(max_workers=workers) as ex:
            try:
                for (c_rows, c_ngs, c_stats, c_run,
                     c_logs) in ex.map(_extract_chunk_star, args):
                    # ワーカーが出した警告を親のログへ出し直す。同じ警告は
                    # ワーカーごとに1回ずつ出るので、文言で重複を除く。
                    for level, message in c_logs:
                        if (level, message) not in relayed_logs:
                            relayed_logs.add((level, message))
                            logger.log(level, "%s", message)
                    if should_cancel is not None and should_cancel():
                        # 実行中のチャンクは走り切るが、未着手のチャンクは
                    # 下の except で取り消す
                        raise Cancelled(tr("中止しました({done}/{v}シート処理済み)",
                                           done=done,
                                           v=len(sheet_names)))
                    if run_stats is not None and c_run is not None:
                        run_stats.merge(c_run)
                    ngs_by_sheet: dict[str, list] = {}
                    for n in c_ngs:
                        ngs_by_sheet.setdefault(n.sheet, []).append(n)
                    for row, stat in zip(c_rows, c_stats):
                        name = row[0]
                        _account(name, row, ngs_by_sheet.get(name, []), stat)
                        done += 1
                        if progress:
                            progress(done, len(sheet_names), name)
            except BaseException:
                # 中止・失敗時は、まだ着手していないチャンクを取り消す。
                # これが無いと、with を抜けるときに投入済みの全チャンクが
                # 終わるまで待たされ、中止しても完走と同じ時間がかかる。
                # (実行中のチャンクは走り切る ―― 途中で殺すことはしない)
                ex.shutdown(wait=False, cancel_futures=True)
                raise

    coverage = Coverage.from_stats(
        stats, sheets_total=len(rows), sheets_clean=len(rows) - len(ng_sheets))
    # 値の申告は、ルールと種別ごとに1行へまとめてログに出す(並列でも
    # 1回だけ。数千シートで毎回出すと埋もれるため)。
    _log_notices({(k, rname): n for k, rname, n in coverage.notices})
    log_outside(outside)
    return WorkbookResult(
        profile=profile, header_rows=profile.header_rows, rows=rows,
        ngs=all_ngs, sheets_skipped=len(skipped_sheets), ng_sheets=ng_sheets,
        elapsed_sec=time.perf_counter() - t0, coverage=coverage,
        stats=run_stats, notice_sheets=notice_sheets,
        skipped_sheets=skipped_sheets, outside_limits=outside)


def run_extraction(
    excel_path: str | Path,
    profile_name: str,
    toml_path: str | Path,
    out_dir: str | Path = "./out",
    out_tag: Optional[str] = None,
    debug: bool = False,
    ng_placeholders: bool = True,
    clean_values: bool = True,
    progress: Optional[Callable[[int, int, str], None]] = None,
    workers: Optional[int] = None,
    lang: Optional[str] = None,
    timestamp: bool = False,
    collect_stats: bool = True,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> RunResult:
    """Excelブック1冊を処理してCSV等をファイル出力する(CLI/GUI用)。

    プログラムから組み込む場合は extract_workbook() を推奨。

    lang: 出力CSVの固定見出しの言語。省略時は chozu.i18n の現在の表示言語。
    timestamp: True で出力ファイル名の末尾に日時を付ける
        (output_SPEC_20260722_153000.csv)。上書きせず履歴を残したいとき用。
    """
    excel_path = Path(excel_path)
    out_dir = make_out_dir(out_dir)
    tag = out_tag or profile_name
    if timestamp:
        # 上書きせず履歴が残るよう、ファイル名末尾に日時を付ける。
        tag = f"{tag}_{timestamp_suffix()}"
    csv_path, ng_path = (out_dir / n for n in output_names(tag))

    opt = ExtractOptions(debug=debug, ng_placeholders=ng_placeholders,
                         clean_values=clean_values,
                         collect_stats=collect_stats)
    logger.info(tr("読み込み中: {0} (プロファイル={1})", excel_path.name, profile_name))
    res = extract_workbook(excel_path, profile_name, toml_path,
                           options=opt, progress=progress, workers=workers,
                           should_cancel=should_cancel)

    # 使った設定の素性をログに刻む(設定の取り違え/未保存の検知)
    stamp = res.profile.stamp
    if stamp is not None:
        logger.info(tr("設定: {0}", stamp.oneline()))

    _save_pair(
        csv_path, ng_path,
        lambda p: save_csv(p, _csv_header(res.header_rows, lang), res.rows),
        lambda p: save_ng_csv(p, res.ngs, lang=lang, stamp=stamp))

    logger.info(
        tr("完了: {0}シート処理 ({1}除外, NG {2}件, {3:.1f}秒) → {4}",
           res.sheets_done, res.sheets_skipped, len(res.ngs),
           res.elapsed_sec, " / ".join(p.name for p in (csv_path, ng_path))))
    return RunResult(csv_path, ng_path, res.sheets_done,
                     res.sheets_skipped, len(res.ngs), res.elapsed_sec,
                     res.ng_sheets, ngs=res.ngs, coverage=res.coverage,
                     stats=res.stats, profile=res.profile,
                     notice_sheets=res.notice_sheets,
                     skipped_sheets=res.skipped_sheets,
                     outside_limits=res.outside_limits)


@dataclass
class BatchResult:
    succeeded: list                 # [(入力Path, RunResult|WorkbookResult)]
    failed: list                    # [(入力Path, エラーメッセージ)]
    merged_csv: Optional[Path] = None
    merged_ng: Optional[Path] = None
    outputs: dict = field(default_factory=dict)
        # 入力Path -> (本体CSV, NG CSV)。結合時は空(merged_csv/merged_ng)。


def make_out_dir(out_dir: "str | Path") -> Path:
    """出力フォルダを作る。chozu が新しく作った out/ には .gitignore も置く。

    中身は帳票の値そのものなので、git にうっかり入らないようにする。
    もとからある out/ や別の名前のフォルダには置かない。ほかの道具の
    ファイルまで git から外れてしまうため。
    """
    out_dir = Path(out_dir)
    target = next((d for d in (out_dir, out_dir.parent)
                   if d.name == "out" and not d.exists()), None)
    out_dir.mkdir(parents=True, exist_ok=True)
    if target is not None:
        try:
            (target / ".gitignore").write_text(
                "# created by chozu: real form data, keep out of git / "
                "中身は実データです\n*\n", encoding="utf-8", newline="\n")
        except OSError:      # 書けなくても、抽出は止めない
            pass
    return out_dir


def expand_inputs(patterns: list[str | Path]) -> list[Path]:
    """globパターン/パスの列を実ファイル一覧に展開する。

    Windowsのシェルはワイルドカードを展開しないため、chozu側で解決する。
    Excelが開いているときのロックファイル(~$*.xlsx)は自動で除外する。
    """
    files: list[Path] = []
    for pat in patterns:
        pat = str(pat)
        if any(ch in pat for ch in "*?["):
            base = Path(pat)
            root = Path(base.anchor or ".")
            rel = pat[len(str(base.anchor)):] if base.anchor else pat
            found = sorted(root.glob(rel))
        else:
            found = [Path(pat)]
        for f in found:
            if f.name.startswith("~$"):
                continue  # Excelのロックファイル
            if f not in files:
                files.append(f)
    return files


def source_labels(files: "Iterable[Path]") -> "dict[Path, str]":
    """まとめた CSV の「元ファイル」列に書く名前。

    ふつうはファイル名だけ。別のフォルダに同じ名前のブックがあるときは、
    その組だけ、区別がつくところまで上のフォルダ名を付ける
    (`10月/仕様書.xlsx` と `11月/仕様書.xlsx`)。
    """
    groups: dict = {}
    for f in files:
        groups.setdefault(os.path.normcase(f.name), []).append(f)
    out: dict = {}
    for group in groups.values():
        # 相対パスと絶対パスが混ざっても上のフォルダまで見られるようにする
        parts = {f: Path(os.path.abspath(f)).parts for f in group}

        def distinct(n: int) -> int:
            return len({tuple(map(os.path.normcase, p[-n:]))
                        for p in parts.values()})

        depth, most = 1, distinct(0)    # p[-0:] は全体
        while distinct(depth) < most:
            depth += 1
        for f, p in parts.items():
            out[f] = f.name if depth == 1 else "/".join(p[-depth:])
    return out


def _save_pair(csv_path: Path, ng_path: Path, save_main: Callable,
               save_ng: Callable) -> None:
    """本体CSVとNGレポートを書く。前の結果を上書きしたら、ログに1行出す。

    前の結果は手で直してあるかもしれないので、無言では消さない。自動処理が
    止まらないよう、確認はせず知らせるだけにする。片方だけ書いて失敗した
    ときも、上書きした分は知らせる。
    """
    replaced = []
    try:
        for path, save in ((csv_path, save_main), (ng_path, save_ng)):
            existed = path.exists()
            save(path)
            if existed:
                replaced.append(path.name)
    finally:
        if replaced:
            logger.info(
                tr("前の結果を上書きしました: {0}(残したいときは --timestamp、"
                   "画面では「出力名に日時」)", " / ".join(replaced)))


def _write_failed(e: OSError) -> str:
    return tr("書き出せませんでした。Excel などで開いていれば閉じてください: {e}", e=e)


def run_batch(
    patterns: list[str | Path],
    profile_name: str,
    toml_path: str | Path,
    out_dir: str | Path = "./out",
    merge: bool = False,
    merge_tag: Optional[str] = None,
    debug: bool = False,
    ng_placeholders: bool = True,
    clean_values: bool = True,
    progress: Optional[Callable[[int, int, str], None]] = None,
    workers: Optional[int] = None,
    lang: Optional[str] = None,
    timestamp: bool = False,
    collect_stats: bool = True,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> BatchResult:
    """複数ブックを一括処理する。1ファイルの失敗で全体を止めない。

    Args:
        patterns:  ファイルパスまたはglobパターンの列
        merge:     True なら全ファイルを1つのCSVへ結合
                   (先頭に「元ファイル」列を追加。DB取込向け)。
                   NGレポートにも「元ファイル」列が右端に付く
        merge_tag: 結合CSVのタグ(省略時はプロファイル名+"_merged")
        timestamp: True で各出力ファイル名の末尾に日時を付ける
                   (1回の実行内では同じ日時を使い、まとまりを保つ)
    """
    files = expand_inputs(patterns)
    if not files:
        raise SheetError(
            tr(("入力に一致するファイルがありません: {v}(Excelのロックファイル "
                "~$*.xlsx は対象外です)"),
               v=[str(p) for p in patterns]))
    out_dir = make_out_dir(out_dir)
    profile = load_profile(toml_path, profile_name)
    # 出力名は入力のファイル名(拡張子抜き)から作る。別フォルダの同名
    # ブック(a/x.xlsx と b/x.xlsx)は同じ出力名になり、後のものが前の
    # 結果を黙って上書きしていた。2つ目以降には連番を付けて分ける。
    # 名前の違うブックでも重なることがある: p.xlsx のNGレポートと
    # p_ng.xlsx の本体CSVは、どちらも output_<プロファイル>_p_ng.csv になる。
    # そこでブック名ではなく、実際に書くファイル名の全部で比べる。
    out_stems: dict[Path, str] = {}
    _taken: set[str] = set()
    _stems: set[str] = set()

    def _names(stem: str) -> set:
        return {os.path.normcase(x)
                for x in output_names(f"{profile_name}_{stem}")}

    for f in files:
        stem, n = f.stem, 1
        while _names(stem) & _taken:
            n += 1
            stem = f"{f.stem}_{n}"
        _taken |= _names(stem)
        out_stems[f] = stem
        if n > 1 and not merge:
            new = output_names(f"{profile_name}_{stem}")[0]
            if os.path.normcase(f.stem) in _stems:
                logger.warning(
                    tr("同じ名前のブックが複数あります: {0} の出力名を {1} として"
                       "区別します", f, new))
            else:
                logger.warning(
                    tr("{0} の出力名がほかのブックの出力と重なるので、{1} にします",
                       f, new))
        _stems.add(os.path.normcase(f.stem))
    if profile.stamp is not None:
        logger.info(tr("設定: {0}", profile.stamp.oneline()))
    # 1回の実行では同じ日時サフィックスを使う(ファイル間のまとまりを保つ)
    stamp_sfx = f"_{timestamp_suffix()}" if timestamp else ""
    opt = ExtractOptions(debug=debug, ng_placeholders=ng_placeholders,
                         clean_values=clean_values,
                         collect_stats=collect_stats)

    succeeded: list = []
    failed: list = []
    outputs: dict = {}
    merged_rows: list[list[str]] = []
    merged_ngs: list[NgRecord] = []
    labels = source_labels(files) if merge else {}
    header = None

    for fi, f in enumerate(files, start=1):
        logger.info("[%d/%d] %s", fi, len(files), f.name)
        try:
            res = extract_workbook(f, profile, toml_path=toml_path,
                                   options=opt, progress=progress,
                                   workers=workers,
                                   should_cancel=should_cancel)
        except Cancelled:
            # 中止はファイル失敗として飲み込まず、そのまま上へ伝える。
            raise
        except (KeyboardInterrupt, SystemExit, MemoryError):
            # 中断要求やリソース枯渇はファイル失敗として飲み込まず、
            # 呼び出し元へそのまま伝播させる。
            raise
        except Exception as e:  # ファイル単位で継続(壊れたブック等)
            logger.error(tr("失敗: {0} ({1})", f.name, e))
            failed.append((f, str(e)))
            continue
        if merge:
            header = res.header_rows
            merged_rows.extend([labels[f]] + r for r in res.rows)
            merged_ngs.extend(replace(n, source=labels[f]) for n in res.ngs)
        else:
            tag = f"{profile_name}_{out_stems[f]}{stamp_sfx}"
            csv_path, ng_path = (out_dir / n for n in output_names(tag))
            try:
                _save_pair(
                    csv_path, ng_path,
                    lambda p: save_csv(p, _csv_header(res.header_rows, lang),
                                       res.rows),
                    lambda p: save_ng_csv(p, res.ngs, lang=lang,
                                          stamp=profile.stamp))
            except OSError as e:
                # 前の結果を Excel で開いたまま、など。このブックだけ失敗に
                # して、残りは続ける。
                msg = _write_failed(e)
                logger.error(tr("失敗: {0} ({1})", f.name, msg))
                failed.append((f, msg))
                continue
            outputs[f] = (csv_path, ng_path)
        succeeded.append((f, res))

    merged_csv = None
    merged_ng = None
    if merge and header is not None:
        tag = (merge_tag or f"{profile_name}_merged") + stamp_sfx
        merged_csv, merged_ng = (out_dir / n for n in output_names(tag))
        src_label = _t("report.source_file", lang=lang)
        sheet_label = _t("report.sheet_name", lang=lang)
        # マージ時のデータ行は [元ファイル, シート名, 値...]。単一ヘッダ行を
        # その桁に合わせる(大項目行は出さない)。
        merged_header = [src_label, sheet_label] + list(header[1])

        def save(csv_path: Path, ng_path: Path) -> None:
            _save_pair(
                csv_path, ng_path,
                lambda p: save_csv(p, merged_header, merged_rows),
                lambda p: save_ng_csv(p, merged_ngs, lang=lang,
                                      stamp=profile.stamp, with_source=True))

        try:
            save(merged_csv, merged_ng)
        except OSError as e:
            # 全部読んだ後なので、捨てずに別の名前で残す。ただし成功とは
            # しない ―― 元の名前のファイルは古いままで、それを読む後工程が
            # 気づけないため。
            spare = [out_dir / n for n in output_names(
                f"{tag}_{timestamp_suffix()}")]
            try:
                save(*spare)
            except OSError:
                raise e from None       # 別の名前でも書けない
            raise ChozuError(
                tr("{v}\n結果は別の名前で保存しました: {v2}",
                   v=_write_failed(e),
                   v2=" / ".join(p.name for p in spare))) from e

    logger.info(tr("一括処理: {0}成功 / {1}失敗", len(succeeded), len(failed)))
    for f, msg in failed:
        logger.info(tr("  失敗: {0} — {1}", f.name, msg))
    return BatchResult(succeeded, failed, merged_csv, merged_ng, outputs)


def _csv_header(header_rows, lang: Optional[str] = None) -> list[str]:
    """本体CSVの単一ヘッダ行を組み立てる。

    大項目(セクション名)の行は出力しない ―― 以前は「0.概要 / 1.部品 …」
    の見出し行を先頭に出していたが、セクション0の名前はハードコードの
    "0.概要" で意味が薄く、かつデータ行の先頭(シート名列)とも桁がずれて
    いた。項目名の行だけを残し、先頭にシート名列の見出しを補ってデータ行
    ([シート名, 値...])と桁を合わせる。
    """
    sheet_label = _t("report.sheet_name", lang=lang)
    return [sheet_label] + list(header_rows[1])


def save_csv(path: Path, header, rows) -> None:
    """本体CSVを書き出す。header は単一のヘッダ行(list[str])。"""
    # utf-8-sig: Excelでそのまま開いても文字化けしない
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


# ---------------------------------------------------------------------------
# NGレポートの集計・読み込み・差分(ダッシュボード/検証UIから使う純関数)
# ---------------------------------------------------------------------------

#: _ng.csv の1行目に刻む素性行の接頭辞(save_ng_csv / load_ng_csv 共通)
_STAMP_PREFIX = "# chozu:"

_REQUIRED_NG = ("NG1", "NG2")           # 必須項目の非検出
_FAIL_NG = ("NG1", "NG2", "NG11", "NG12")  # 非検出(UNUSED以外)


@dataclass
class NgSummary:
    """NGレコードの集計。ダッシュボードの各グラフの元データ。

    - by_item:  項目名 → 非検出件数(UNUSED除く)。弱いルールの特定に使う。
    - by_type:  NG種別 → 件数(UNUSED含む)。原因の当たりをつける。
    - by_sheet: シート名 → 非検出件数(UNUSED除く)。ワーストシート抽出。
                元ファイルの分かる記録は「ファイル / シート」で分ける。
    - unused_values: 余りセルの値 → 出現数。取りこぼし候補の頻度。
    件数の多い順に整えたリストは top_* で得られる。
    """
    by_item: dict[str, int]
    by_type: dict[str, int]
    by_sheet: dict[str, int]
    unused_values: dict[str, int]

    @staticmethod
    def _top(d: dict[str, int], n: Optional[int]) -> list[tuple[str, int]]:
        items = sorted(d.items(), key=lambda kv: (-kv[1], kv[0]))
        return items[:n] if n else items

    def top_items(self, n: Optional[int] = None): return self._top(self.by_item, n)
    def top_sheets(self, n: Optional[int] = None): return self._top(self.by_sheet, n)
    def top_unused(self, n: Optional[int] = None): return self._top(self.unused_values, n)

    def type_counts(self) -> list[tuple[str, int]]:
        # 種別は件数順ではなく決まった順で返す(グラフの並びを安定させる)。
        order = ["NG1", "NG2", "NG11", "NG12", "UNUSED"]
        return [(t, self.by_type.get(t, 0)) for t in order
                if self.by_type.get(t, 0)]


def sheet_label(n: "NgRecord") -> str:
    """画面に出すシートの名前。元ファイルが分かれば「ファイル / シート」。"""
    return f"{n.source} / {n.sheet}" if n.source else n.sheet


def summarize_ngs(ngs: "list[NgRecord]") -> NgSummary:
    """NGレコード列を集計して NgSummary にする(純関数・決定論)。"""
    by_item: dict[str, int] = {}
    by_type: dict[str, int] = {}
    by_sheet: dict[str, int] = {}
    unused_values: dict[str, int] = {}
    for n in ngs:
        by_type[n.ng_type] = by_type.get(n.ng_type, 0) + 1
        if n.ng_type == "UNUSED":
            if n.pattern:
                unused_values[n.pattern] = unused_values.get(n.pattern, 0) + 1
            continue
        if n.ng_type in _FAIL_NG:
            if n.name:
                by_item[n.name] = by_item.get(n.name, 0) + 1
            sheet = sheet_label(n)
            by_sheet[sheet] = by_sheet.get(sheet, 0) + 1
    return NgSummary(by_item, by_type, by_sheet, unused_values)


#: NG種別の全て(言語に依らない固定のコード)。
NG_TYPES = ("NG1", "NG2", "NG11", "NG12", "UNUSED")


def load_ng_csv(path: "str | Path", strict: bool = False
                ) -> "list[NgRecord]":
    """save_ng_csv が書いた _ng.csv を NgRecord 列へ読み戻す。

    列は位置で読む(見出しは言語で変わるが、NG種別コードは言語非依存)。
    required は種別から復元する(NG1/NG2=必須、NG11/NG12=任意、UNUSED=なし)。
    差分ビューや過去結果のダッシュボード表示に使う。

    strict: True で、NGレポートの形をしていない行(列が足りない、NG種別が
        既知のコードでない)があれば ChozuError にする。既定(False)では
        従来どおり読める行だけを拾う。`chozu diff` は strict で読む ――
        本体CSVなど別のファイルを渡すと1件も読めず、「NGが全て解消した」
        という誤った差分になるため。
    """
    out: list[NgRecord] = []
    name = Path(path).name
    try:
        # UNUSED の行にはセルの値がそのまま入る。長い特記事項でも読める
        # よう、1フィールドの上限(既定 131072 文字)を引き上げておく。
        csv.field_size_limit(max(csv.field_size_limit(), 10_000_000))
        with open(path, "r", newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            rows = list(reader)
    except UnicodeDecodeError:
        raise ChozuError(
            tr(("{name}: UTF-8 で読めません。chozu が出力した "
                "_ng.csv を指定してください(Excelで開いて別の文字コードで保存し直すと読めなくなります)"),
               name=name)) from None
    except csv.Error as e:
        raise ChozuError(tr("{name}: CSVとして読めません({e})", name=name, e=e)) from None
    if strict:
        body_ = rows
        while body_ and body_[0] and str(body_[0][0]).startswith(_STAMP_PREFIX):
            body_ = body_[1:]
        for i, row in enumerate(body_[1:], start=len(rows) - len(body_) + 2):
            if not any(c.strip() for c in row):
                continue
            if len(row) < 5 or row[3] not in NG_TYPES:
                raise ChozuError(
                    tr(("{name}: {i}行目がNGレポートの形ではありません(4列目のNG種別は "
                        "{v} のいずれか)。chozu extract が出力した "
                        "_ng.csv を指定してください"),
                       name=name,
                       i=i,
                       v=' / '.join(NG_TYPES)))
    # 先頭には素性行(# chozu: ...)と見出し行が来る。どちらも読み飛ばす。
    # 素性行は後から足したので、無い古いCSVもそのまま読める。
    # 読み飛ばすのは **先頭の** 素性行だけ。全行から "#" 始まりを除くと、
    # シート名が "#001" のようなシートのNGが丸ごと消えてしまう。
    body = rows
    while body and body[0] and str(body[0][0]).startswith(_STAMP_PREFIX):
        body = body[1:]
    for row in body[1:]:                 # 残りの先頭は見出し行
        if len(row) < 5:
            continue
        sheet, section, name, ng_type, pattern = row[:5]
        if not ng_type:
            continue
        # 「元ファイル」は右端の7列目。まとめた結果だけにあり、古い CSV には無い
        out.append(NgRecord(sheet, section, name, ng_type, pattern,
                            ng_type in _REQUIRED_NG,
                            row[6] if len(row) > 6 else ""))
    return out


@dataclass
class NgDiff:
    """2つのNGレコード集合の差分(結果CSVの比較ビュー用)。

    キーは (シート, セクション, 項目, 種別, 検索パターン)。両方に元ファイルの
    名前があれば、それもキーに入れる。
    - regressions: 旧に無く新に有る(悪化)
    - fixes:       旧に有り新に無い(改善)
    - common:      両方に有る(継続)
    - source_note: 元ファイルについて知らせること。無ければ None。
        "missing_column"  片方にだけ元ファイルの名前がある。ファイルを見ずに
                          比べたので、同じ名前のシートは区別できていない
        "no_common_file"  NGのあるファイルに共通するものが無い。別の帳票として
                          比べている
    実行はしない ―― 既存の2つの結果を突き合わせるだけ。両者は同じ入力集合・
    同じ設定で作られている前提(そうでないと差分の意味が薄れる)。
    """
    regressions: list["NgRecord"]
    fixes: list["NgRecord"]
    common_count: int
    source_note: Optional[str] = None

    @property
    def n_regressions(self) -> int: return len(self.regressions)
    @property
    def n_fixes(self) -> int: return len(self.fixes)


def _ng_key(n: "NgRecord", by_source: bool):
    return (n.source if by_source else "",
            n.sheet, n.section, n.name, n.ng_type, n.pattern)


def diff_ngs(old: "list[NgRecord]", new: "list[NgRecord]") -> NgDiff:
    """old→new のNG差分を求める(純関数・決定論)。"""
    old_src = {n.source for n in old if n.source}
    new_src = {n.source for n in new if n.source}
    # NGが1件も無い側は、列があったかどうか分からない。食い違いとはみなさない
    # (全部直ったときに、同じ名前のシートの改善がまとめられないように)
    by_source = bool((old_src or not old) and (new_src or not new))
    note = None
    if not by_source and (old_src or new_src):
        note = "missing_column"
    elif old_src and new_src and not old_src & new_src:
        note = "no_common_file"
    old_by = {_ng_key(n, by_source): n for n in old}
    new_by = {_ng_key(n, by_source): n for n in new}
    old_keys, new_keys = set(old_by), set(new_by)
    def _sorted(keys, src):
        return [src[k] for k in sorted(keys)]
    return NgDiff(
        regressions=_sorted(new_keys - old_keys, new_by),
        fixes=_sorted(old_keys - new_keys, old_by),
        common_count=len(old_keys & new_keys),
        source_note=note)


@dataclass
class NgFilter:
    """NGレコードの絞り込み条件(ダッシュボード/差分ビュー共通)。

    すべて任意。指定しない項目は「絞らない」。純粋な述語なので、集計前に
    かければダッシュボードの全グラフとカバレッジ表示が同じ枠で揃う。

    - ng_types:  残すNG種別の集合(例 {"NG1","NG2"})。None は全種別。
    - section:   セクション名(完全一致)。None は全セクション。
    - required:  True=必須のみ / False=任意のみ / None=両方。
                 UNUSED は必須の概念が無いため、required を指定すると外れる。
    - sheet_contains: シート名の部分一致(大文字小文字を区別しない)。
    """
    ng_types: "Optional[set[str]]" = None
    section: Optional[str] = None
    required: Optional[bool] = None
    sheet_contains: Optional[str] = None

    def matches(self, n: "NgRecord") -> bool:
        if self.ng_types is not None and n.ng_type not in self.ng_types:
            return False
        if self.section is not None and n.section != self.section:
            return False
        if self.required is not None:
            if n.ng_type == "UNUSED" or bool(n.required) != self.required:
                return False
        if self.sheet_contains:
            if self.sheet_contains.casefold() not in str(n.sheet).casefold():
                return False
        return True

    def apply(self, ngs: "list[NgRecord]") -> "list[NgRecord]":
        return [n for n in ngs if self.matches(n)]


def sections_of(ngs: "list[NgRecord]") -> "list[str]":
    """NGレコードに現れるセクション名を昇順で返す(絞り込みUIの選択肢用)。"""
    return sorted({str(n.section) for n in ngs if str(n.section)})


def ng_types_of(ngs: "list[NgRecord]") -> "list[str]":
    """現れるNG種別を既定の並び(NG1→UNUSED)で返す。"""
    order = ["NG1", "NG2", "NG11", "NG12", "UNUSED"]
    present = {n.ng_type for n in ngs}
    return [t for t in order if t in present]


def save_ng_csv(path: Path, ngs: list[NgRecord],
                lang: Optional[str] = None,
                stamp: "Optional[ConfigStamp]" = None,
                with_source: bool = False) -> None:
    """NGレポートを出力する。

    with_source: 右端に「元ファイル」列を足す(複数ブックをまとめたとき)。
          右端なので、列の位置で読んでいるものには影響しない。

    lang: 見出し文言の言語("ja"/"en")。省略時は chozu.i18n の現在の
          表示言語。UIの表示言語とは独立に指定できる ―― 例えば画面は
          英語で使いつつ、同僚と共有するCSVは日本語で出す、といった
          運用ができる。
          なお列名は chozu が生成する固定見出しのみが対象で、
          プロファイル(TOML)でユーザーが指定した項目名やシート名は
          翻訳しない(帳票そのものの言語なので)。

    NG種別 "UNUSED" の行は、どのルールにも採用されず ignore_words にも
    該当しなかった「余ったセルの値」を表す(検索パターン欄にその値が入る)。
    設定の取りこぼし(拾うべき項目を見落としていないか)の確認に使える。
    """
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if stamp is not None:
            # 素性行: CSVの1行目に「どの設定で出したか」を残す。
            # 先頭を # にして、表計算ソフトでも一目で注記と分かるようにする。
            w.writerow([f"{_STAMP_PREFIX} {stamp.oneline(translate=False)}"])
        w.writerow([_t("report.sheet_name", lang=lang),
                    _t("report.section", lang=lang),
                    _t("report.item_name", lang=lang),
                    _t("report.ng_type", lang=lang),
                    _t("report.search_pattern", lang=lang),
                    _t("report.required", lang=lang)]
                   + ([_t("report.source_file", lang=lang)]
                      if with_source else []))
        req_yes = _t("report.required_yes", lang=lang)
        req_no = _t("report.required_no", lang=lang)
        for n in ngs:
            if n.ng_type == "UNUSED":
                req_cell = ""       # 未使用セルは規則ではないので必須欄は空
            else:
                req_cell = req_yes if n.required else req_no
            w.writerow([n.sheet, n.section, n.name, n.ng_type,
                        n.pattern, req_cell]
                       + ([n.source] if with_source else []))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

#: --fail-on に該当したときの終了コード。1(実行の失敗)・2(引数の誤り)
#: と区別できるようにしてある ―― 「動いたがNGがある」は失敗ではない。
EXIT_NG = 3


def main(argv=None) -> int:
    from chozu import summary, trace_json   # 循環importを避けて遅延
    ap = argparse.ArgumentParser(
        description=tr("chozu — 帳票型ExcelからのCSV抽出"))
    ap.add_argument("excel", nargs="+",
                    help=tr("入力Excelファイル(複数可、globパターン可: './in/*.xlsx')"))
    ap.add_argument("profile", help=tr("プロファイル名(例: SPEC)"))
    ap.add_argument("--toml", default=DEFAULT_TOML,
                    help=tr("設定TOMLファイル(既定: {DEFAULT_TOML})", DEFAULT_TOML=DEFAULT_TOML))
    ap.add_argument("--out-dir", default="./out", help=tr("出力先ディレクトリ"))
    ap.add_argument("--no-stats", action="store_true",
                    help=tr("分析用の集計を行わない(大量処理での数%%の短縮)"))
    ap.add_argument("--timestamp", action="store_true",
                    help=tr("出力ファイル名の末尾に日時を付ける(上書きせず履歴を残す)"))
    ap.add_argument("--tag", default=None, help=tr("出力ファイル名タグ"))
    ap.add_argument("--no-ng-in-csv", action="store_true",
                    help=tr("NG1/NG2プレースホルダを本体CSVに入れない"))
    ap.add_argument("--no-clean-values", action="store_true",
                    help=tr("図番表記等のクリーンアップを無効化"))
    ap.add_argument("--merge", action="store_true",
                    help=tr("全入力を1つのCSVへ結合(「元ファイル」列を追加)"))
    ap.add_argument("--workers", type=int, default=None,
                    help=tr("並列プロセス数(既定: 自動 / 1で逐次)"))
    ap.add_argument("--lang", default=None,
                    help=tr("メッセージと出力CSVの見出しの言語(ja/en)。"
                         "省略時、メッセージは環境変数 CHOZU_LANG か OS の言語、"
                         "CSVの見出しは CHOZU_LANG か ja"))
    ap.add_argument("--debug", action="store_true", help=tr("デバッグログ出力"))
    ap.add_argument("--format", choices=("text", "json"), default="text",
                    help=tr(("json: 実行結果(カバレッジ・NG件数・要注意ルール・出力先)"
                             "を1つのJSONで標準出力へ出す。ログは標準エラーに出るので混ざらない")))
    ap.add_argument("--fail-on", choices=("ng", "any"), default=None,
                    help=tr(("ng: 必須NG(NG1/NG2)があれば終了コード{EXIT_NG}。"
                             "any: 任意NG(NG11/NG12)も含める。既定はNGがあっても0"),
                            EXIT_NG=EXIT_NG))
    args = ap.parse_args(argv)
    from chozu.i18n import output_language
    out_lang = output_language(args.lang)

    logging.basicConfig(
        level=logging.DEBUG if args.debug else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S")
    if args.lang is not None:
        from chozu.i18n import available_languages
        if args.lang not in available_languages():
            ap.error(tr("--lang {lang!r} は使えません(使えるのは: {v})",
                        lang=args.lang,
                        v=', '.join(available_languages())))
    if args.tag and safe_filename(args.tag) != args.tag:
        ap.error(tr(("--tag {tag!r} はファイル名に使えない文字を含みます(フォルダは "
                     "--out-dir で指定します)"),
                    tag=args.tag))
    try:
        files = expand_inputs(args.excel)
        if len(files) == 1 and not args.merge:
            run = run_extraction(files[0], args.profile, args.toml,
                                 out_dir=args.out_dir, out_tag=args.tag,
                                 timestamp=args.timestamp,
                                 collect_stats=not args.no_stats,
                                 debug=args.debug,
                                 ng_placeholders=not args.no_ng_in_csv,
                                 clean_values=not args.no_clean_values,
                                 workers=args.workers, lang=out_lang)
            report = summary.from_run(files[0], run)
        else:
            res = run_batch(args.excel, args.profile, args.toml,
                            out_dir=args.out_dir, merge=args.merge,
                            merge_tag=args.tag, debug=args.debug,
                            ng_placeholders=not args.no_ng_in_csv,
                            clean_values=not args.no_clean_values,
                            workers=args.workers, lang=out_lang,
                            timestamp=args.timestamp,
                            collect_stats=not args.no_stats)
            report = summary.from_batch(res)
        if args.format == "json":
            trace_json.print_json(report, indent=True)
        if report["failed"]:
            return 1
        if summary.should_fail(report, args.fail_on):
            return EXIT_NG
    except (ChozuError, OSError):
        # 設定ミス・開けないブック・書けない出力先など、想定内の失敗。
        # トレースバックは利用者の役に立たないので出さず、呼び出し元(cli)
        # がメッセージだけを表示する(--format json ならJSONでも返す)。
        raise
    except Exception:
        logger.exception(tr("処理に失敗しました"))
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
