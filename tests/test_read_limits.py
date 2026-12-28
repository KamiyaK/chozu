# -*- coding: utf-8 -*-
"""読み取る範囲の上限(プロファイルの max_row / max_col)。書かなければ従来どおり全部読む。"""
import csv
import json
import textwrap

import pytest

openpyxl = pytest.importorskip("openpyxl")

from chozu import cli, core


def toml(extra: str = "") -> str:
    return textwrap.dedent('''\
        [ini]
        schema_version = 4

        [P]
        section_headers = [["1.寸法", 1]]
        rules = [
          [],
          [
            { mark = '外径', at = [0, 1], name = "dia" },
            { mark = '全長', at = [0, 1], name = "length" },
            { mark = '備考', at = [0, 1], name = "note", required = false },
          ],
        ]
        ''').replace("[P]\n", "[P]\n" + extra)


def book(path, far=None, sheets=1, offset=False):
    wb = openpyxl.Workbook()
    for i in range(sheets):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = f"S{i + 1}"
        r0 = 3 if offset else 1                   # 使用範囲が A1 から始まらないシート
        c = "C" if offset else "A"
        v = "D" if offset else "B"
        ws[f"{c}{r0}"] = "1.寸法"
        ws[f"{c}{r0 + 1}"], ws[f"{v}{r0 + 1}"] = "外径", f"{30 + i}mm"
        ws[f"{c}{r0 + 2}"], ws[f"{v}{r0 + 2}"] = "全長", "300mm"
        ws["A40"], ws["B40"] = "備考", "下のほうに書いた注記"      # 40行目
        ws["Z5"] = "右のほうのメモ"                                  # Z列
        if far:
            ws[far] = "x"
    wb.save(path)


def extract(tmp_path, extra="", **kw):
    book(tmp_path / "b.xlsx", **{k: v for k, v in kw.items() if k in ("far", "sheets", "offset")})
    (tmp_path / "c.toml").write_text(toml(extra), encoding="utf-8")
    args = ["extract", str(tmp_path / "b.xlsx"), "P", "--toml", str(tmp_path / "c.toml"),
            "--out-dir", str(tmp_path / "o"), "--tag", "t", *kw.get("args", [])]
    rc = cli.main(args)
    out = tmp_path / "o" / "output_t.csv"
    rows = list(csv.DictReader(open(out, encoding="utf-8-sig", newline=""))) if out.exists() else []
    unused = []
    ng = tmp_path / "o" / "output_t_ng.csv"
    if ng.exists():
        unused = [r for r in csv.reader(open(ng, encoding="utf-8-sig", newline="")) if "UNUSED" in r]
    return rc, rows, unused


def test_without_limits_everything_is_read(tmp_path):
    rc, rows, unused = extract(tmp_path)
    assert rc == 0 and rows[0]["note"] == "下のほうに書いた注記"
    assert any("右のほうのメモ" in " ".join(r) for r in unused)


def test_cells_beyond_the_limits_are_not_read(tmp_path):
    rc, rows, unused = extract(tmp_path, "max_row = 20\nmax_col = \"J\"\n")
    assert rc == 0
    assert (rows[0]["dia"], rows[0]["length"]) == ("30mm", "300mm")
    assert rows[0]["note"] == ""                             # 40行目は読まない（任意項目なので空欄。NG11 は _ng.csv）
    assert not any("右のほうのメモ" in " ".join(r) for r in unused)   # Z列は UNUSED にも出ない


@pytest.mark.parametrize("value, n", [(26, 26), ("Z", 26), ("z", 26), ("AZ", 52), ("XFD", 16384), (1, 1)])
def test_max_col_accepts_numbers_and_letters(tmp_path, value, n):
    (tmp_path / "c.toml").write_text(toml(f"max_col = {value!r}\n".replace("'", '"')), encoding="utf-8")
    assert core.load_profile(tmp_path / "c.toml", "P").max_col == n


@pytest.mark.parametrize("line", ["max_row = 0", "max_row = -1", "max_row = 1048577", "max_row = 1.5",
                                  'max_row = "20"', "max_row = true", "max_col = 16385", 'max_col = "AAAA"',
                                  'max_col = "A1"', "max_col = 0", 'max_col = ""'])
def test_bad_limits_are_config_errors(tmp_path, line):
    (tmp_path / "c.toml").write_text(toml(line + "\n"), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="max_"):
        core.load_profile(tmp_path / "c.toml", "P")


def test_check_reports_bad_limits(tmp_path, capsys):
    (tmp_path / "c.toml").write_text(toml("max_col = \"A1\"\n"), encoding="utf-8")
    rc = cli.main(["check", str(tmp_path / "c.toml")])
    out = capsys.readouterr()
    assert rc != 0 and "max_col" in out.out + out.err


def test_far_away_cell_is_still_an_error_with_limits(tmp_path):
    """右下の端（XFD1048576）にセルが残ったシートは、上限を書いても読めない（calamine はシートを開いた
    時点で使用範囲全体を確保するため）。プロセスごと落ちずに、シート名つきのエラーで止まる。"""
    rc, rows, _ = extract(tmp_path, "max_row = 100\nmax_col = 30\n", far="XFD1048576")
    assert rc != 0 and rows == []


def test_limits_cut_a_sheet_whose_cells_reach_far_but_fit_in_memory(tmp_path):
    """使用範囲は広いが読める大きさのシート（Z1000 にメモ）: 上限の外は読まない。"""
    rc, rows, unused = extract(tmp_path, "max_row = 50\nmax_col = 20\n", far="Z1000")
    assert rc == 0 and rows[0]["dia"] == "30mm" and not unused


def test_sheet_not_starting_at_a1_keeps_positions(tmp_path):
    """使用範囲が C3 から始まるシートでも、上限ありと上限なしで同じ値を読む（列がずれない）。"""
    a = extract(tmp_path / "a" if (tmp_path / "a").mkdir() is None else None, offset=True)
    b = extract(tmp_path / "b" if (tmp_path / "b").mkdir() is None else None,
                "max_row = 1000\nmax_col = 100\n", offset=True)
    assert a[0] == b[0] == 0 and a[1] == b[1] and a[1][0]["dia"] == "30mm"


def test_limit_smaller_than_the_start_of_the_sheet(tmp_path):
    rc, rows, _ = extract(tmp_path, "max_col = 2\n", offset=True)   # 帳票は C 列から: 何も読めない
    assert rows[0]["dia"] == "NG1"


def test_parallel_and_sequential_agree_with_limits(tmp_path):
    seq = extract(tmp_path / "s" if (tmp_path / "s").mkdir() is None else None,
                  "max_row = 20\nmax_col = \"J\"\n", sheets=70, args=["--workers", "1"])
    par = extract(tmp_path / "p" if (tmp_path / "p").mkdir() is None else None,
                  "max_row = 20\nmax_col = \"J\"\n", sheets=70, args=["--workers", "2"])
    assert seq[1] == par[1] and len(seq[1]) == 70 and all(r["note"] == "" for r in seq[1])


def test_preview_trace_uses_the_same_limits(tmp_path):
    import json
    book(tmp_path / "b.xlsx")
    (tmp_path / "c.toml").write_text(toml("max_row = 20\n"), encoding="utf-8")
    rc = cli.main(["preview", str(tmp_path / "b.xlsx"), "P", "--toml", str(tmp_path / "c.toml"), "--all",
                   "--format", "jsonl", "-o", str(tmp_path / "t.jsonl")])
    rec = json.loads((tmp_path / "t.jsonl").read_text(encoding="utf-8").splitlines()[0])
    note = next(r for r in rec["rules"] if r["name"] == "note")
    assert rc == 0 and note["value"] in ("", None) and note.get("ng") == "NG11"


# ---------------------------------------------------------------- [ini] に書くと全品種の既定
TWO = textwrap.dedent('''\
    [ini]
    schema_version = 4
    {ini}
    [A]
    {a}
    section_headers = [["1.寸法", 1]]
    rules = [[], [{{ mark = '外径', at = [0, 1], name = "dia" }}]]

    [B]
    {b}
    section_headers = [["1.寸法", 1]]
    rules = [[], [{{ mark = '外径', at = [0, 1], name = "dia" }}]]
    ''')


def limits(tmp_path, ini="", a="", b=""):
    (tmp_path / "c.toml").write_text(TWO.format(ini=ini, a=a, b=b), encoding="utf-8")
    return {n: (core.load_profile(tmp_path / "c.toml", n).max_row, core.load_profile(tmp_path / "c.toml", n).max_col)
            for n in ("A", "B")}


def test_ini_limits_apply_to_every_kind_without_its_own(tmp_path):
    assert limits(tmp_path, ini='max_row = 200\nmax_col = "AZ"') == {"A": (200, 52), "B": (200, 52)}


def test_kind_overrides_ini_per_key(tmp_path):
    got = limits(tmp_path, ini='max_row = 200\nmax_col = "AZ"', a="max_row = 50", b='max_col = "XFD"')
    assert got == {"A": (50, 52), "B": (200, 16384)}        # 書いた項目だけ品種の値。XFD = 列は全部読む


def test_no_limits_anywhere_reads_everything(tmp_path):
    assert limits(tmp_path) == {"A": (None, None), "B": (None, None)}
    assert limits(tmp_path, a="max_row = 10") == {"A": (10, None), "B": (None, None)}


def test_bad_ini_limit_is_a_config_error(tmp_path):
    (tmp_path / "c.toml").write_text(TWO.format(ini="max_row = 0", a="", b=""), encoding="utf-8")
    with pytest.raises(core.ProfileError, match=r"\[ini\] max_row"):
        core.load_profile(tmp_path / "c.toml", "A")
# ---------------------------------------------------------------- 上限の外に値があることの申告
def run(tmp_path, extra="", **kw):
    book(tmp_path / "b.xlsx", **kw)
    (tmp_path / "c.toml").write_text(toml(extra), encoding="utf-8")
    prof = core.load_profile(tmp_path / "c.toml", "P")
    return core.extract_workbook(tmp_path / "b.xlsx", prof)


@pytest.mark.parametrize("extra, cells, a1", [
    ("max_row = 20\n", 2, "A40"),                      # 備考の目印と値
    ('max_col = "J"\n', 1, "Z5"),                      # 右のメモだけ
    ('max_row = 20\nmax_col = "J"\n', 3, "Z5"),        # 両方。角を二重に数えない。最初は上の行から
    ("max_row = 39\n", 2, "A40"),
    ("max_row = 40\n", 0, None),                       # ちょうど内側
    ('max_col = "Z"\n', 0, None),
    ("", 0, None),
])
def test_values_outside_the_limits_are_counted(tmp_path, extra, cells, a1):
    got = run(tmp_path, extra).outside_limits
    assert [(o.sheet, o.cells, o.a1) for o in got] == ([("S1", cells, a1)] if cells else [])


def test_outside_count_when_the_used_range_does_not_start_at_a1(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["C5"], ws["D9"], ws["E12"], ws["F12"] = "a", " ", "b", "None"      # 空白だけ・None は値ではない
    wb.save(tmp_path / "x.xlsx")
    for limits, want in (({"max_row": 5}, (1, "E12")), ({"max_col": 2}, (2, "C5")),
                         ({"max_col": 4}, (1, "E12")), ({"max_row": 3, "max_col": 1}, (2, "C5"))):
        o = core.WorkbookReader(tmp_path / "x.xlsx", need_formats=False, **limits).sheet_index("Sheet").outside
        assert (o.cells, o.a1) == want, limits


def test_empty_sheet_with_limits(tmp_path):
    openpyxl.Workbook().save(tmp_path / "x.xlsx")
    r = core.WorkbookReader(tmp_path / "x.xlsx", need_formats=False, max_row=1, max_col=1)
    assert r.sheet_index("Sheet").outside is None


def test_outside_is_logged_once_and_never_shows_the_value(tmp_path, capsys, caplog):
    rc, _, _ = extract(tmp_path, "max_row = 20\n", sheets=3, args=["--format", "json"])
    got = capsys.readouterr()
    assert rc == 0                                              # 終了コードは変えない
    lines = [x for x in (r.getMessage() for r in caplog.records) if "max_row / max_col" in x]
    assert len(lines) == 1 and "A40" in lines[0] and "6" in lines[0]
    assert "下のほうに書いた注記" not in lines[0]
    d = json.loads(got.out)
    assert d["totals"]["outside_limits"] == 6
    out = d["files"][0]["outside_limits"]
    assert (out["sheets"], out["cells"], out["first_truncated"]) == (3, 6, False)
    assert out["first"][0] == {"sheet": "S1", "a1": "A40", "cells": 2}
    assert "下のほうに書いた注記" not in json.dumps(out, ensure_ascii=False)


def test_json_says_zero_and_names_skipped_sheets(tmp_path, capsys):
    extract(tmp_path, 'skip_sheets = ["S2"]\n', sheets=3, args=["--format", "json"])
    d = json.loads(capsys.readouterr().out)
    f = d["files"][0]
    assert f["skipped_sheets"] == ["S2"] and f["sheets_skipped"] == 1 == d["totals"]["sheets_skipped"]
    assert f["sheets_done"] + f["sheets_skipped"] == 3           # 入力 = 処理 + 除外
    assert f["outside_limits"] == {"sheets": 0, "cells": 0, "first": [], "first_truncated": False}


def test_parallel_and_merge_report_the_same(tmp_path, capsys):
    book(tmp_path / "b.xlsx", sheets=70)
    (tmp_path / "c.toml").write_text(toml('max_row = 20\nskip_sheets = ["S70"]\n'), encoding="utf-8")
    prof = core.load_profile(tmp_path / "c.toml", "P")
    one = core.extract_workbook(tmp_path / "b.xlsx", prof, workers=1)
    two = core.extract_workbook(tmp_path / "b.xlsx", prof, workers=2)
    assert len(one.outside_limits) == 69 and one.outside_limits == two.outside_limits
    assert one.rows == two.rows and two.skipped_sheets == ["S70"]
    capsys.readouterr()
    args = ["extract", str(tmp_path / "b.xlsx"), "P", "--toml", str(tmp_path / "c.toml"),
            "--out-dir", str(tmp_path / "m"), "--merge", "--format", "json"]
    assert cli.main(args) == 0
    d = json.loads(capsys.readouterr().out)
    out = d["files"][0]["outside_limits"]
    assert out["cells"] == 138 and len(out["first"]) == 50 and out["first_truncated"]


# ---------------------------------------------------------------- preview / dump / try でも同じ申告
def outside_lines(caplog):
    return [m for m in (r.getMessage() for r in caplog.records) if "max_row / max_col の外" in m]


@pytest.mark.parametrize("cmd", [
    ["preview", "--all", "--workers", "1"],
    ["preview", "--ng"],                                # HTML を出さなかったシートの分も数える
    ["preview", "--all", "--format", "jsonl", "-o", "{d}/t.jsonl"],
    ["preview", "--all", "--format", "sources", "-o", "{d}/s.md"],
    ["dump"],
    ["dump", "-o", "{d}/d.jsonl"],
    ["try", "--rule", "{{ mark = '外径', at = [0, 1] }}"],
    ["try", "--rule", "{{ mark = '外径', at = [0, 1] }}", "--format", "json"],
])
def test_every_command_reports_values_outside_the_limits(tmp_path, capsys, caplog, cmd):
    caplog.set_level("INFO")
    book(tmp_path / "b.xlsx", sheets=3)
    c = tmp_path / "c.toml"
    rest = [a.format(d=tmp_path) for a in cmd[1:]]
    if cmd[0] == "preview":
        rest += ["--out-dir", str(tmp_path / "p")]
    args = [cmd[0], str(tmp_path / "b.xlsx"), "P", "--toml", str(c), *rest]

    c.write_text(toml("max_row = 20\n"), encoding="utf-8")
    assert cli.main(args) == 0
    (line,) = outside_lines(caplog)                     # 1回だけ
    assert "3シート" in line and "6セル" in line and "A40" in line
    assert "下のほうに書いた注記" not in line
    out = capsys.readouterr().out
    if cmd[0] == "dump" and "-o" not in cmd:            # 標準出力は JSONL のまま
        assert len([json.loads(x) for x in out.splitlines()]) == 3
    if "json" in cmd:
        json.loads(out)

    caplog.clear()
    c.write_text(toml("max_row = 40\n"), encoding="utf-8")
    assert cli.main(args) == 0 and outside_lines(caplog) == []


def test_preview_of_one_sheet_reports_only_that_sheet(tmp_path, caplog):
    book(tmp_path / "b.xlsx", sheets=3)
    (tmp_path / "c.toml").write_text(toml("max_row = 20\n"), encoding="utf-8")
    assert cli.main(["preview", str(tmp_path / "b.xlsx"), "P", "--toml", str(tmp_path / "c.toml"),
                     "--sheet", "S2", "-o", str(tmp_path / "p.html")]) == 0
    (line,) = outside_lines(caplog)
    assert "1シート" in line and "'S2'" in line


def test_parallel_preview_reports_once_and_can_stay_quiet(tmp_path, caplog):
    from chozu import preview
    book(tmp_path / "b.xlsx", sheets=40)
    (tmp_path / "c.toml").write_text(toml("max_row = 20\n"), encoding="utf-8")
    args = (tmp_path / "b.xlsx", "P", tmp_path / "c.toml")
    preview.build_previews(*args, which="all", out_dir=tmp_path / "p", workers=2)
    (line,) = outside_lines(caplog)
    assert "40シート" in line and "80セル" in line and "'S1'" in line
    caplog.clear()
    preview.build_previews(*args, which="all", out_dir=tmp_path / "p", workers=1, warn_outside=False)
    assert outside_lines(caplog) == []                  # GUI: 抽出で知らせてあるので繰り返さない
