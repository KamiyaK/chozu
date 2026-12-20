# -*- coding: utf-8 -*-
"""range-truncated: 終わりの行を数字で決めた range の下に、まだ値の行が続く。"""

from pathlib import Path

import pytest
from openpyxl import Workbook

from chozu import core

ROOT = Path(__file__).resolve().parents[1]


def _notices(tmp_path, rows, at, extra_rules="", when="", tail=""):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "1.明細"
    ws["A2"] = "部品"
    for i, v in enumerate(rows):
        if v is not None:
            ws.cell(3 + i, 1, v)
    ws["A20"] = "2.検査"
    ws["A21"] = "温度"
    ws["B21"] = 30
    xlsx = tmp_path / "b.xlsx"
    wb.save(xlsx)
    toml = tmp_path / "c.toml"
    toml.write_text(f'''[ini]
schema_version = 4
[T]
section_headers = [["1.明細", 1], ["2.検査", 2]]
rules = [[], [
  {{ mark = "部品", at = {at}, mode = "range", name = "parts"{when} }},
  {extra_rules}
], [ {{ mark = "温度", at = [0, 1], name = "temp" }} ]]
{tail}''', encoding="utf-8")
    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=False, normalizer=prof.normalizer)
    trace = core.SheetTrace()
    core.extract_sheet("Sheet", reader.sheet_index("Sheet"), prof,
                       core.ExtractOptions(), trace=trace)
    return [n for rt in trace.rule_traces for n in rt.notices
            if n.kind == "range-truncated"]


def test_rows_continue_below_range(tmp_path):
    ns = _notices(tmp_path, ["P1", "P2", "P3", "P4", "P5"], "[1, 0, 2, 0]")
    assert len(ns) == 1
    n = ns[0]
    assert (n.rule, n.row, n.note) == ("parts", 5, "+3")
    assert n.output == "P1/P2"


@pytest.mark.parametrize("rows,why", [
    (["P1", "P2", None, "P4"], "直下は空行"),
    (["P1", "P2", "合計"], "合計の行"),
    (["P1", "P2"], "下に何も無い"),
])
def test_not_raised(tmp_path, rows, why):
    assert _notices(tmp_path, rows, "[1, 0, 2, 0]") == [], why


def test_open_range_is_not_checked(tmp_path):
    assert _notices(tmp_path, ["P1", "P2", "P3"], '[1, 0, "F", 0]') == []


def test_next_landmark_is_a_boundary(tmp_path):
    ns = _notices(tmp_path, ["P1", "P2", "備考", "x"], "[1, 0, 2, 0]",
                  extra_rules='{ mark = "備考", at = [0, 1], name = "note" },')
    assert ns == []


def test_raised_even_when_condition_does_not_hold(tmp_path):
    """when は必須かどうかを切り替えるだけ。値は出力されるので申告する。"""
    ns = _notices(tmp_path, ["P1", "P2", "P3"], "[1, 0, 2, 0]",
                  when=', required = "never"',
                  tail='[T.when.never]\nrule = "temp"\nequals = "999"\n')
    assert len(ns) == 1


def test_realistic_sample():
    res = core.extract_workbook(ROOT / "examples" / "realistic_sample.xlsx", "SPEC",
                                toml_path=ROOT / "examples" / "realistic_sample.toml")
    got = [(k, r, c) for k, r, c in res.coverage.notices if k == "range-truncated"]
    assert got == [("range-truncated", "bom_no", 1)]   # 仕様_B202 の明細の下の注記
