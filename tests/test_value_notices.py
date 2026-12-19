# -*- coding: utf-8 -*-
"""値の申告(ValueNotice)のテスト。

「読めないもの・劣化するものは黙って通さず申告する」ための仕組み。
NG とは別で、値を出す場合(日付でない数値を日付にした)も、値を空にする
場合(日付として表せない値)もある。抽出結果の JSON・トレース・ログの
どこからでも追えることを確かめる。
"""

import logging
import re
import textwrap
from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

import chozu
from chozu import core, summary, trace_json
from chozu.preview import collect_traces

# ---- テスト用のブック --------------------------------------------------------

#: (ラベル, 値, 表示形式, mode)
CASES = [
    ("D_NUM", 1234567, None, "date"),            # 日付の書式なし → 変換+申告
    ("D_SMALL", 3, None, "date"),                # シリアル 1〜60
    ("D_60", 60, None, "date"),                  # 実在しない 1900-02-29
    ("D_NEG", -5, None, "date"),                 # 表せない → 空
    ("D_BOOL", True, None, "date"),              # 真偽値 → 空
    ("D_TIME", 0.5, "h:mm", "date"),             # 時刻 → そのまま
    ("D_DUR", 46113.5, "[h]:mm", "date"),        # 経過時間 → そのまま
    ("D_OK", 46113, "yyyy/mm/dd", "date"),       # 日付の書式あり → 申告なし
    ("D_STR", "2026/4/1", None, "date"),         # 文字列 → 解釈しない・申告なし
    ("F_DATE", 46113, 'yyyy"年"m"月"d"日"', "format"),   # 日付書式に format
    ("F_OK", 35, '0"mm"', "format"),             # 正常 → 申告なし
]


def _book(tmp_path: Path, n_sheets: int = 1, optional: bool = False,
          allow_empty: bool = False) -> tuple[Path, Path]:
    wb = Workbook()
    wb.remove(wb.active)
    for s in range(n_sheets):
        ws = wb.create_sheet(f"S{s + 1}")
        for i, (label, value, fmt, _mode) in enumerate(CASES, start=1):
            ws.cell(i, 1, label)
            cell = ws.cell(i, 2, value)
            if fmt:
                cell.number_format = fmt
    xlsx = tmp_path / "n.xlsx"
    wb.save(xlsx)
    extra = ""
    if optional:
        extra += ", required = false"
    if allow_empty:
        extra += ", allow_empty = true"
    rules = ",\n".join(
        f'  {{ mark = "^{label}$", at = [0, 1], name = "{label.lower()}", '
        f'mode = "{mode}"{extra} }}'
        for label, _v, _f, mode in CASES)
    toml = tmp_path / "n.toml"
    toml.write_text(textwrap.dedent(f'''\
        [ini]
        schema_version = 4
        [N]
        section_headers = [["__none__", 1]]
        rules = [[
        {rules}
        ], []]
        '''), encoding="utf-8")
    return xlsx, toml


def _values(res: "core.WorkbookResult") -> dict:
    header = res.profile.header_rows[1]
    return dict(zip(["sheet"] + header, res.rows[0]))


def _notice_counts(res) -> dict:
    return {(k, r): n for k, r, n in res.coverage.notices}


# ---- 値と申告 ---------------------------------------------------------------

def test_values_and_notices(tmp_path):
    xlsx, toml = _book(tmp_path)
    res = core.extract_workbook(xlsx, "N", toml_path=toml, workers=1)
    v = _values(res)
    got = _notice_counts(res)

    assert v["d_num"] == "5280-02-15"
    assert got[("date-from-number", "d_num")] == 1

    assert v["d_small"] == "1900-01-02"          # 変換結果は変えない
    assert got[("date-serial-1900", "d_small")] == 1
    assert got[("date-from-number", "d_small")] == 1   # 下位種別なので両方に数える

    assert got[("date-serial-1900", "d_60")] == 1

    assert v["d_neg"] == "NG2"                   # 空 → 必須なら NG2
    assert got[("date-unconvertible", "d_neg")] == 1
    assert v["d_bool"] == "NG2"
    assert got[("date-bool", "d_bool")] == 1

    assert v["d_time"] == "12:00:00"
    assert got[("date-time-only", "d_time")] == 1
    assert got[("date-time-only", "d_dur")] == 1

    assert v["f_date"] == "2026-04-01"
    assert got[("format-date", "f_date")] == 1

    # 申告しないもの
    assert v["d_ok"] == "2026-04-01"
    assert v["d_str"] == "2026/4/1"
    assert v["f_ok"] == "35mm"
    named = {r for _k, r in got}
    assert not named & {"d_ok", "d_str", "f_ok"}


def test_unconvertible_is_ng12_when_optional(tmp_path):
    xlsx, toml = _book(tmp_path, optional=True)
    res = core.extract_workbook(xlsx, "N", toml_path=toml, workers=1)
    ng = {(n.name, n.ng_type) for n in res.ngs if n.ng_type != "UNUSED"}
    assert ("d_neg", "NG12") in ng and ("d_bool", "NG12") in ng


def test_allow_empty_keeps_the_notice(tmp_path):
    """allow_empty で NG にならなくても、変換できなかった事実は残す。"""
    xlsx, toml = _book(tmp_path, allow_empty=True)
    res = core.extract_workbook(xlsx, "N", toml_path=toml, workers=1)
    assert not [n for n in res.ngs if n.name in ("d_neg", "d_bool")]
    got = _notice_counts(res)
    assert got[("date-unconvertible", "d_neg")] == 1
    assert got[("date-bool", "d_bool")] == 1


@pytest.mark.parametrize("workers", [1, 2])
def test_notices_aggregate_and_log_once(tmp_path, caplog, workers):
    """並列でも件数は同じで、ログはルールと種別ごとに1行。"""
    xlsx, toml = _book(tmp_path, n_sheets=40)
    with caplog.at_level(logging.WARNING, logger="chozu"):
        res = core.extract_workbook(xlsx, "N", toml_path=toml, workers=workers)
    got = _notice_counts(res)
    assert got[("date-from-number", "d_num")] == 40
    lines = [r.getMessage() for r in caplog.records
             if "'d_num'" in r.getMessage()]
    assert len(lines) == 1 and "40" in lines[0], lines


def test_run_json_has_notices(tmp_path):
    xlsx, toml = _book(tmp_path)
    run = core.run_extraction(xlsx, "N", toml, out_dir=tmp_path / "out")
    report = summary.from_run(xlsx, run)
    assert report["totals"]["notices"]["date-from-number"] == 3   # num, small, 60
    assert report["totals"]["notices"]["date-unconvertible"] == 1
    entries = report["files"][0]["coverage"]["notices"]
    assert {"kind": "date-bool", "rule": "d_bool", "count": 1} in entries


def test_trace_has_notices(tmp_path):
    """トレースでは「空欄だった」と「値はあったが日付にできなかった」を区別できる。"""
    xlsx, toml = _book(tmp_path)
    rec = collect_traces(xlsx, "N", toml, which="all")[0]
    rules = {r["name"]: r for r in rec["rules"]}
    neg = rules["d_neg"]
    assert neg["ng"] == "NG2"
    assert neg["notices"][0]["kind"] == "date-unconvertible"
    assert neg["notices"][0]["raw"] == "-5"
    assert neg["notices"][0]["a1"] == "B4"
    n60 = [n for n in rules["d_60"]["notices"] if n["kind"] == "date-serial-1900"]
    assert n60[0]["note"] == "1900-02-29"
    small = [n for n in rules["d_small"]["notices"]
             if n["kind"] == "date-serial-1900"]
    assert small[0]["output"] == "1900-01-02" and small[0]["note"] == "1900-01-03"
    assert rules["d_ok"]["notices"] == []


def test_trace_and_extract_agree(tmp_path):
    """プレビュー(トレース)と抽出で、申告の件数が一致する。"""
    xlsx, toml = _book(tmp_path)
    res = core.extract_workbook(xlsx, "N", toml_path=toml, workers=1)
    rec = collect_traces(xlsx, "N", toml, which="all")[0]
    from_trace: dict = {}
    for r in rec["rules"]:
        for n in r["notices"]:
            key = (n["kind"], r["name"])
            from_trace[key] = from_trace.get(key, 0) + 1
    assert from_trace == _notice_counts(res)


# ---- 形式による違い(xls/ods) ------------------------------------------------

def _index(grid, fmts=None, **attrs):
    idx = core.SheetIndex(grid, fmts or {})
    for k, v in attrs.items():
        setattr(idx, k, v)
    return idx


def _rule(mode):
    prof_rule = core.Rule(pattern="^L$", regex=re.compile("^L$"), offsets=(0, 1),
                          name="x", mode=mode, occurrence=1, required=True)
    return prof_rule


def _apply(index, mode):
    notices: list = []
    value, _cells = core.apply_rule_at(index, _rule(mode), 1, 1, 1, False, set(),
                                       notices=notices)
    return value, [n.kind for n in notices]


def test_format_unavailable_for_workbooks_without_formats():
    idx = _index([["L", 35]], formats_available=False)
    value, kinds = _apply(idx, core.MODE_FORMAT)
    assert value == "35" and kinds == ["format-unavailable"]
    # 書式を読めるブックでは申告しない
    value, kinds = _apply(_index([["L", 35]]), core.MODE_FORMAT)
    assert kinds == []


def test_serial_1900_not_for_ods():
    """ods には Excel の1900年うるう年の扱いが無いので、1日ずれの申告は出さない。"""
    _v, kinds = _apply(_index([["L", 3]], excel_1900=False), core.MODE_DATE)
    assert kinds == ["date-from-number"]
    _v, kinds = _apply(_index([["L", 3]]), core.MODE_DATE)
    assert kinds == ["date-serial-1900", "date-from-number"]


def test_reader_sets_workbook_flags(tmp_path):
    xlsx, _toml = _book(tmp_path)
    reader = core.WorkbookReader(xlsx, need_formats=True)
    idx = reader.sheet_index("S1")
    assert idx.formats_available and idx.excel_1900
    reader2 = core.WorkbookReader(xlsx, need_formats=False)
    assert not reader2.sheet_index("S1").formats_available


@pytest.mark.parametrize("serial,label", [
    (1, "1900-01-01"), (59, "1900-02-28"), (60, "1900-02-29"),
    (61, "1900-03-01"), (2, "1900-01-02")])
def test_excel_1900_label(serial, label):
    assert core._excel_1900_label(serial) == label


def test_notice_kinds_are_documented():
    ref = (Path(chozu.__file__).parent / "AGENT_REFERENCE.md").read_text(
        encoding="utf-8")
    guide = (Path(__file__).resolve().parents[1] / "docs" / "USER_GUIDE.md")
    for kind in core.NOTICE_KINDS:
        assert f"`{kind}`" in ref, kind
        if guide.exists():
            assert f"`{kind}`" in guide.read_text(encoding="utf-8"), kind


def test_1904_book_plain_number_and_no_serial_1900(tmp_path):
    """1904年日付システムのブック: 日付の書式が無い数値は1904年基準で日付にし、
    date-serial-1900(1900年日付システムだけの話)は出さない。"""
    import openpyxl
    from openpyxl import Workbook
    from chozu import core
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "1.日付"
    ws["A2"], ws["B2"] = "日1", 30
    ws["A3"], ws["B3"] = "日2", 46113
    wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    path = tmp_path / "b1904.xlsx"
    wb.save(path)
    assert core.workbook_date1904(path)
    toml = tmp_path / "c.toml"
    toml.write_text('''[ini]
schema_version = 4
[T]
section_headers = [["1.日付", 1]]
rules = [[], [
  { mark = "日1", at = [0, 1], name = "d1", mode = "date" },
  { mark = "日2", at = [0, 1], name = "d2", mode = "date" },
]]
''', encoding="utf-8")
    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(path, need_formats=False, normalizer=prof.normalizer)
    trace = core.SheetTrace()
    row, _ngs = core.extract_sheet("Sheet", reader.sheet_index("Sheet"), prof,
                                   core.ExtractOptions(), trace=trace)[:2]
    kinds = {n.rule: n.kind for rt in trace.rule_traces for n in rt.notices}
    assert kinds == {"d1": "date-from-number", "d2": "date-from-number"}
    outs = {n.rule: n.output for rt in trace.rule_traces for n in rt.notices}
    assert outs == {"d1": "1904-01-31", "d2": "2030-04-02"}


def test_1900_book_is_not_1904(tmp_path):
    from openpyxl import Workbook
    from chozu import core
    wb = Workbook()
    path = tmp_path / "b.xlsx"
    wb.save(path)
    assert not core.workbook_date1904(path)
    assert not core.workbook_date1904(tmp_path / "missing.xlsx")
