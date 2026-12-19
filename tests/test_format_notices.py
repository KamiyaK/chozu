# -*- coding: utf-8 -*-
"""mode="format" の書式の申告(format-not-applied / format-partial)。

書式に関する動きは、必ずこの表に行を足して確かめる
(書式、値 → 出す値、申告の種別)。申告が出ないケースも同じ表に入れる。
"""

import pytest
from openpyxl import Workbook

from chozu import core

NA, PT = "format-not-applied", "format-partial"

TABLE = [
    # --- 申告しない(再現できる / 落ちても意味が変わらない / 書式が無いに等しい)
    ("General", 5, "5", None),
    ("@", 5, "5", None),
    ("0", 211.2, "211.2", None),                    # 整数丸めだけ(有効数字を守る)
    ("#,##0.00", 1.5, "1.50", None),
    ("0%", 0.85, "85%", None),
    ('0"mm"', 35, "35mm", None),
    ('[Red]0"mm"', 35, "35mm", None),               # 色だけ落ちる
    ('0"mm"_);(0"mm")', 35, "35mm", None),          # 配置だけ落ちる、正の値
    ("#,##0;(#,##0)", 1234, "1,234", None),         # 会計書式の正の値
    ('[$-411]#,##0"円"', 5, "5円", None),           # ロケールだけの指定
    ('0.0" "', 5, "5.0 ", None),
    # 色・配置・ロケールだけの指定は取り除いてから判定する(実帳票で多かった形)
    ("0.0_ ", 10, "10.0", None),
    ("0.0_ ", 10.6, "10.6", None),
    ("0_ ", 632, "632", None),                      # 整数丸めだけ → 従来どおり素の値
    ("[Red]#,##0", 1234, "1,234", None),
    ("#,##0_ ", 1234, "1,234", None),
    ("[$-411]#,##0", 1234, "1,234", None),
    ("0.0_);\\(0.0\\)", 7.6, "7.6", None),           # 会計書式の正の値
    ("0.0_);\\(0.0\\)", 7, "7.0", None),
    # --- format-not-applied(再現できないので素の値)
    ("0.00E+00", 0.000123, "0.000123", NA),         # 指数
    ("# ?/?", 0.5, "0.5", NA),                      # 分数
    ('# ?/?"インチ"', 0.5, "0.5", NA),
    ("[>100]0;0", 5, "5", NA),                      # 条件付き
    ("¥#,##0", 1235, "1235", NA),                   # 引用されていない通貨記号
    # --- format-partial(一部だけ再現)
    ('¥#,##0"円"', 1235, "1,235円", PT),            # 通貨記号が落ちる
    ('[$¥-411]#,##0"円"', 5, "5円", PT),
    ('0"x"0', 12, "12x", PT),                       # 2つ目の数値が落ちる
    ("#,##0;(#,##0)", -1234, "-1,234", PT),         # 負の数の括弧が落ちる
    ('0"mm"_);(0"mm")', -35, "-35mm", PT),
    ("0.0_);\\(0.0\\)", -7.6, "-7.6", PT),          # 負の値の括弧は落ちる
    ('#,##0.0;-#,##0.0;"-"', 0, "0.0", PT),         # 0 用の表示が落ちる
    ('0;-0;"-"', 0, "0", PT),                       # 1つ目が "0" だけでも同じ
    ("0;(0)", -5, "-5", PT),
    ('0;-0;"-"', 5, "5", None),                     # 正の値には申告しない
    # --- 数値でない値には申告しない
    ("0.00E+00", "abc", "abc", None),
    ("¥#,##0", True, "TRUE", None),
]


@pytest.mark.parametrize("fmt,value,out,notice", TABLE)
def test_format_table(fmt, value, out, notice):
    assert core.format_number_ex(value, fmt) == (out, notice)
    assert core.format_number(value, fmt) == out


def test_one_judgement():
    """再現するかどうかは format_plan 1か所。should_apply_format はそれを返すだけ。"""
    for fmt, *_ in TABLE:
        assert core.should_apply_format(fmt) == core.format_plan(fmt)[0]


TOML = '''[ini]
schema_version = 4
[T]
section_headers = [["1.仕様", 1]]
rules = [[], [
  { mark = "指数", at = [0, 1], name = "exp", mode = "format" },
  { mark = "通貨", at = [0, 1], name = "yen", mode = "format" },
  { mark = "普通", at = [0, 1], name = "mm", mode = "format" },
  { mark = "文字", at = [0, 1], name = "txt", mode = "text" },
  { mark = "範囲", at = [0, 1, 0, 1], name = "rng", mode = "range" },
  { mark = "空", at = [0, 1], name = "empty", mode = "format" },
  { mark = "文字列", at = [0, 1], name = "str", mode = "format" },
]]
'''


def test_extraction_reports_with_format_in_note(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "1.仕様"
    rows = [("指数", 0.000123, "0.00E+00"), ("通貨", 1235, '¥#,##0"円"'),
            ("普通", 35, '0"mm"'), ("文字", 0.000123, "0.00E+00"),
            ("範囲", 0.000123, "0.00E+00"), ("空", None, "0.00E+00"),
            ("文字列", "abc", "0.00E+00")]
    for i, (label, v, fmt) in enumerate(rows, 2):
        ws.cell(i, 1, label)
        c = ws.cell(i, 2, v)
        c.number_format = fmt
    xlsx = tmp_path / "f.xlsx"
    wb.save(xlsx)
    toml = tmp_path / "f.toml"
    toml.write_text(TOML, encoding="utf-8")

    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=prof.uses_format_mode,
                                 normalizer=prof.normalizer)
    trace = core.SheetTrace()
    core.extract_sheet("Sheet", reader.sheet_index("Sheet"), prof,
                       core.ExtractOptions(), trace=trace)
    got = {n.rule: (n.kind, n.output, n.note)
           for rt in trace.rule_traces for n in rt.notices}
    assert got == {
        "exp": (NA, "0.000123", "0.00E+00"),
        "yen": (PT, "1,235円", '¥#,##0"円"'),
    }
