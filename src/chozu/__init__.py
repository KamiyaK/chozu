# -*- coding: utf-8 -*-
"""chozu — 帳票型Excelからの構造化データ抽出エンジン

「人が読むために作られた」Excel帳票から、ランドマーク(ラベルの正規表現)+
相対位置の設定に基づいて値を決定論的に抽出する。

ライブラリとしての基本的な使い方:

    import chozu

    # データとして受け取る(ファイル出力なし)
    result = chozu.extract_workbook("基準書.xlsx", "SPEC",
                                    toml_path="設定.toml")
    for row in result.rows:
        ...                      # そのまま pandas / polars / DB へ

    # CSVまで一括で出したいとき(CLI相当)
    chozu.run_extraction("基準書.xlsx", "SPEC", "設定.toml", out_dir="out")

多言語対応(2つは独立):
    chozu.i18n.set_language("en")          # UIの表示言語・生成文言の既定
    chozu.text_normalize                    # セル値の正規化戦略
        TOML の text_normalize キーで選ぶ("ja"/"nfkc"/"casefold"/"none")。
        帳票の言語に対応するもので、UIの表示言語とは独立。

例外:
    ChozuError を捕まえれば chozu 由来のエラーだけを扱える。
    ProfileError(設定不正)は後方互換のため ValueError/KeyError も継承する。

公開API(この一覧が互換性維持の対象。アンダースコア始まりと
ここに無い名前は内部実装であり、予告なく変わり得る):
    extract_workbook / run_extraction / run_batch / expand_inputs
    load_profile / list_profiles
    ExtractOptions / Profile / Rule / WorkbookResult / RunResult / NgRecord
    BatchResult / save_csv / save_ng_csv
    ChozuError / ProfileError / SheetError
"""

import logging as _logging

from chozu import i18n, text_normalize

from chozu.stats import RuleStat, RunStats, UnusedSpot
from chozu import trace_json
from chozu.core import (
    BatchResult,
    Cancelled,
    ChozuError,
    CondOutcome,
    CondStat,
    Condition,
    ConfigStamp,
    Coverage,
    ExtractOptions,
    NgDiff,
    NgFilter,
    NgSummary,
    ProfileError,
    SheetError,
    NgRecord,
    Profile,
    Rule,
    RunResult,
    WorkbookResult,
    diff_ngs,
    evaluate_conditions,
    expand_inputs,
    extract_workbook,
    list_profiles,
    load_ng_csv,
    load_profile,
    ng_types_of,
    run_batch,
    run_extraction,
    save_csv,
    save_ng_csv,
    sections_of,
    summarize_ngs,
)

__version__ = "0.25.2"

__all__ = [
    "i18n", "text_normalize", "trace_json",
    "ChozuError", "ProfileError", "SheetError", "Cancelled",
    "ExtractOptions", "NgRecord", "Profile", "Rule", "Condition",
    "RunResult", "WorkbookResult", "Coverage", "NgSummary", "NgDiff", "NgFilter",
    "ConfigStamp", "CondStat", "CondOutcome", "evaluate_conditions",
    "RunStats", "RuleStat", "UnusedSpot",
    "extract_workbook", "run_extraction", "run_batch",
    "BatchResult", "expand_inputs",
    "load_profile", "list_profiles",
    "save_csv", "save_ng_csv",
    "summarize_ngs", "load_ng_csv", "diff_ngs",
    "sections_of", "ng_types_of",
    "__version__",
]

# ライブラリ作法: 組み込み先のログ設定を勝手に触らない。
# ハンドラ未設定でも警告が出ないよう NullHandler だけ付ける。
_logging.getLogger("chozu").addHandler(_logging.NullHandler())
