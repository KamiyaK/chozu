"""複数ジョブの合算・教師シートの白・fmt の文字コード・フォルダ追加。"""
import dataclasses
import subprocess
from pathlib import Path

import pytest

from chozu import check, core, scaffold, uihelpers
from chozu.stats import RunStats

SAMPLE = "examples/realistic_sample.xlsx"
TOML = "examples/realistic_sample.toml"


def _cov(**kw):
    base = {f.name: 0 for f in dataclasses.fields(core.Coverage)}
    base.update(conditions=(), notices=())
    base.update(kw)
    return core.Coverage(**base)


# --- 1. カバレッジの合算 ---------------------------------------------------

def test_merged_single_job_is_unchanged(tmp_path):
    cov = core.run_extraction(SAMPLE, "SPEC", TOML, out_dir=tmp_path).coverage
    assert cov.conditions and cov.notices
    assert core.Coverage.merged([("SPEC", cov)]) == cov
    assert core.Coverage.merged([]) is None


def test_merged_covers_every_field():
    """項目を足して合算を忘れたら、ここで落ちる。"""
    values = {f.name: i for i, f in enumerate(
        dataclasses.fields(core.Coverage), 1)}
    values["conditions"] = (core.CondStat("c", 1, 2, 3),)
    values["notices"] = (("date-bool", "r", 4),)
    one = core.Coverage(**values)
    two = core.Coverage.merged([("A", one), ("A", one)])
    for f in dataclasses.fields(core.Coverage):
        got = getattr(two, f.name)
        if f.name == "conditions":
            assert got == (core.CondStat("c", 2, 4, 6),)
        elif f.name == "notices":
            assert got == (("date-bool", "r", 8),)
        else:
            assert got == 2 * values[f.name], f.name


def test_merged_keeps_dead_condition_visible_across_profiles():
    a = _cov(conditions=(core.CondStat("追加", 5, 0, 0),))
    b = _cov(conditions=(core.CondStat("追加", 0, 7, 0),))
    got = core.Coverage.merged([("A", a), ("B", b)]).conditions
    assert [(c.name, c.holds) for c in got] == [("[A] 追加", 5), ("[B] 追加", 0)]


# --- 2. 外れシート ---------------------------------------------------------

def _stats(group, sheets):
    st = RunStats(group=group)
    for name, missing in sheets:
        st.add_signature(name, missing)
    return st


def test_outliers_are_judged_per_profile():
    a = _stats("A", [(f"A{i}", ()) for i in range(30)])
    b = _stats("B", [(f"B{i}", ("え",)) for i in range(3)])
    a.merge(b)
    assert a.sheets == 33
    assert a.outlier_sheets() == []         # B は B の中では全部ふつう
    a.merge(_stats("B", [("B9", ("う", "え"))]))
    assert a.outlier_sheets() == [(["B9"], ("う", "え"), 1, 0.25)]


def test_outliers_within_one_profile_are_unchanged():
    a = _stats("A", [("s1", ()), ("s2", ())])
    a.merge(_stats("A", [("s3", ("x",)), ("s4", ())]))
    assert not a.other_groups
    assert a.outlier_sheets() == [(["s3"], ("x",), 1, 0.25)]


# --- 3. 教師シートの白 -----------------------------------------------------

def test_white_fill_is_not_a_mark(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    from openpyxl.styles import PatternFill
    from openpyxl.styles.colors import Color
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "1.部品"
    colors = {"幅": Color(rgb="FFFFFF00"), "灰": Color(theme=0, tint=-0.15),
              "水色": Color(theme=4, tint=0.6),
              "白テーマ": Color(theme=0), "白RGB": Color(rgb="FFFFFFFF"),
              "白パレット": Color(indexed=9)}
    for r, (label, color) in enumerate(colors.items(), 2):
        for c, v in ((1, label), (2, "値")):
            cell = ws.cell(r, c, v)
            cell.fill = PatternFill("solid", fgColor=color)
    book = tmp_path / "t.xlsx"
    wb.save(book)
    index = core.WorkbookReader(book, need_formats=False).sheet_index(ws.title)
    rules = scaffold.infer_annotated(book, ws.title, index)[1]
    assert [r.name for r in rules] == ["幅", "灰", "水色"]


# --- 4. fmt の文字コード ---------------------------------------------------

def test_fmt_reads_formatter_output_as_utf8(monkeypatch, capsys):
    seen = {}

    def fake_run(args, **kw):
        seen.update(kw)
        out = '+name = "幅・数量"\n'.encode()
        # Windows の既定(cp932)で読もうとしたら、本物と同じように落ちる
        enc = kw.get("encoding") or "cp932"
        return subprocess.CompletedProcess(
            args, 1, out.decode(enc, kw.get("errors") or "strict"), "")

    monkeypatch.setattr(check.shutil, "which", lambda _: "taplo")
    monkeypatch.setattr(check.subprocess, "run", fake_run)
    assert check.fmt(Path("x.toml"), diff_only=True) == 1
    assert "幅・数量" in capsys.readouterr().out


# --- 5. フォルダ追加 -------------------------------------------------------

def test_workbooks_in_folder(tmp_path):
    for n in ("d.ods", "b.xlsm", "c.xls", "a.xlsx", "E.XLSX",
              "~$a.xlsx", "memo.txt", "x.xlsb"):
        (tmp_path / n).touch()
    (tmp_path / "dir.xlsx").mkdir()
    assert {p.name for p in uihelpers.workbooks_in(tmp_path)} == {
        "a.xlsx", "b.xlsm", "c.xls", "d.ods", "E.XLSX"}
    assert uihelpers.WORKBOOK_PATTERNS == "*.xlsx *.xlsm *.xls *.ods"


# --- 画面を通した確認 ------------------------------------------------------

def test_gui_run_keeps_conditions(tmp_path):
    tkinter = pytest.importorskip("tkinter")
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    import time
    from chozu.ui import App
    app = App()
    try:
        app.toml_path.set(str(Path(TOML).resolve()))
        app.out_dir.set(str(tmp_path))
        app.jobs.append({"path": SAMPLE, "profile": "SPEC", "tag": "SPEC",
                         "iid": "x"})
        app._run()
        end = time.time() + 30
        while app.last_coverage is None and time.time() < end:
            app.update()
            time.sleep(0.02)
        assert app.last_coverage.conditions and app.last_coverage.notices
        assert app.last_stats.group == "SPEC"
    finally:
        app.destroy()
