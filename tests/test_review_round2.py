# -*- coding: utf-8 -*-
"""コードレビュー(2巡目)で見つかった不具合・改善の回帰テスト。

合成ブックだけを使い、実データ・社内固有の語は含めない。
"""

import json
import logging
import os
import re
import subprocess
import sys
import textwrap

import pytest

openpyxl = pytest.importorskip("openpyxl")

from chozu import check, core
from chozu.check import check_messages


def _write(tmp_path, toml_text, build, name="b.xlsx"):
    """設定TOMLと合成ブックを書き出して (xlsx, toml) を返す。"""
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent(toml_text), encoding="utf-8")
    wb = openpyxl.Workbook()
    build(wb)
    xlsx = tmp_path / name
    wb.save(xlsx)
    return xlsx, toml


def _row(res):
    return dict(zip(core._csv_header(res.header_rows), res.rows[0]))


# ---------------------------------------------------------------------------
# A1: 目印の前方一致による取り違えを check が警告する
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("pattern, want", [
    ("外径", "外径"),
    ("外径$", "外径"),
    ("品\\s*番", "品番"),
    ("幅\\(mm\\)", "幅(mm)"),
    ("図番|品番", None),          # 選択: 当たる文字列が1つに決まらない
    ("外径.*", None),
    ("[内外]径", None),
    ("\\d+号", None),
    ("", None),
])
def test_literal_of(pattern, want):
    assert check.literal_of(pattern) == want


def _shadow_toml(od_mark):
    return f'''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ {{ mark = "品番", at = [0, 1], name = "pn" }} ],
          [ {{ mark = '{od_mark}', at = [0, 1], name = "od" }},
            {{ mark = "外径公差", at = [0, 1], name = "od_tol" }} ],
        ]
        '''


def _shadow_book(wb):
    ws = wb.active
    ws["A1"] = "品番"; ws["B1"] = "X1"
    ws["A3"] = "1.部品"
    ws["A4"] = "外径公差"; ws["B4"] = "±0.2"     # 公差の行が先に現れる
    ws["A5"] = "外径"; ws["B5"] = 10


def test_check_warns_on_prefix_shadowing(tmp_path):
    xlsx, toml = _write(tmp_path, _shadow_toml("外径"), _shadow_book)
    # 実際に取り違えが起きる設定であること(外径に公差の値が入る)
    assert _row(core.extract_workbook(xlsx, "P", toml_path=toml))["od"] == "±0.2"
    warns = [(w, t) for lv, w, t in check_messages(toml) if lv == "WARN"]
    assert len(warns) == 1
    where, text = warns[0]
    assert where == "[P] rules[1][0]"
    assert "外径公差" in text and "'外径$'" in text


def test_suggested_fix_removes_warning_and_mistake(tmp_path):
    xlsx, toml = _write(tmp_path, _shadow_toml("外径$"), _shadow_book)
    assert check_messages(toml) == []
    got = _row(core.extract_workbook(xlsx, "P", toml_path=toml))
    assert (got["od"], got["od_tol"]) == ("10", "±0.2")


def test_no_shadow_warning_for_same_mark_with_occ(tmp_path):
    """同じ目印を occ で取り分けるのは正当な書き方。警告しない。"""
    _xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "形式", at = [0, 1], name = "f1" },
            { mark = "形式", at = [0, 1], name = "f2", occ = 2 },
            { mark = "形\\\\s*式", at = [0, 1], name = "f3", occ = 3 } ],
        ]
        ''', _shadow_book)
    assert [t for lv, _w, t in check_messages(toml) if "前方一致" in t] == []


# ---------------------------------------------------------------------------
# A3: 並列実行でも、抽出中の警告が親のログに届く
# ---------------------------------------------------------------------------

class _Catch(logging.Handler):
    def __init__(self):
        super().__init__()
        self.messages = []

    def emit(self, record):
        self.messages.append((record.levelno, record.getMessage()))


def _date_format_book(n_sheets):
    def build(wb):
        wb.remove(wb.active)
        for i in range(n_sheets):
            ws = wb.create_sheet(f"S{i:03d}")
            ws["A1"] = "発行"
            ws.cell(1, 2, 46241).number_format = 'yyyy"年"m"月"d"日"'
    return build


_DATE_TOML = '''
    [ini]
    schema_version = 4
    [P]
    section_headers = [["ZZZ", 1]]
    rules = [
      [ { mark = "発行", at = [0, 1], name = "dt", mode = "format" } ],
      [],
    ]
    '''


@pytest.mark.parametrize("workers", [1, 2])
def test_extraction_warnings_reach_parent_logger(tmp_path, workers):
    """以前は並列(workers>=2)のときだけ、警告が0件になっていた。"""
    xlsx, toml = _write(tmp_path, _DATE_TOML, _date_format_book(80))
    core._warned_date_formats.clear()
    catch = _Catch()
    log = logging.getLogger("chozu")
    log.addHandler(catch)
    try:
        res = core.extract_workbook(xlsx, "P", toml_path=toml, workers=workers)
    finally:
        log.removeHandler(catch)
    assert len(res.rows) == 80
    warns = [m for lv, m in catch.messages
             if lv >= logging.WARNING and 'mode="format"' in m]
    # ワーカーが複数でも、同じ警告は1回だけ出る
    assert len(warns) == 1, catch.messages
