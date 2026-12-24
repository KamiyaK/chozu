# -*- coding: utf-8 -*-
"""まとめた NG レポートの「元ファイル」列と、それを使った差分。"""
import csv
import shutil
from pathlib import Path

import pytest

from chozu import core, ngdiff

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "examples" / "realistic_sample.xlsx"
TOML = ROOT / "examples" / "realistic_sample.toml"


def rows(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return [r for r in csv.reader(f) if not r[0].startswith("# chozu")]


def ng(source="", sheet="Sheet1", kind="NG2"):
    return core.NgRecord(sheet, "1.寸法", "width", kind, "幅",
                         kind in ("NG1", "NG2"), source)


@pytest.fixture
def books(tmp_path):
    for month in ("10月", "11月"):
        (tmp_path / month).mkdir()
        shutil.copy(SAMPLE, tmp_path / month / "仕様書.xlsx")
    shutil.copy(SAMPLE, tmp_path / "別.xlsx")
    return [tmp_path / "10月" / "仕様書.xlsx",
            tmp_path / "11月" / "仕様書.xlsx", tmp_path / "別.xlsx"]


def test_merged_report_has_the_source_on_the_right(books, tmp_path):
    res = core.run_batch(books, "SPEC", TOML, tmp_path / "o", merge=True)
    main, report = rows(res.merged_csv), rows(res.merged_ng)
    want = {"10月/仕様書.xlsx", "11月/仕様書.xlsx", "別.xlsx"}
    assert report[0][5:] == ["必須項目", "元ファイル"]
    assert {r[6] for r in report[1:]} == want == {r[0] for r in main[1:]}
    back = core.load_ng_csv(res.merged_ng, strict=True)
    assert {n.source for n in back} == want


def test_single_report_is_unchanged(tmp_path):
    res = core.run_extraction(SAMPLE, "SPEC", TOML, out_dir=tmp_path)
    assert {len(r) for r in rows(res.ng_path)} == {6}
    assert {n.source for n in core.load_ng_csv(res.ng_path)} == {""}


def test_labels(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    def labels(*names):
        return list(core.source_labels([Path(n) for n in names]).values())

    assert labels("a/x.xlsx", "b/y.xlsx") == ["x.xlsx", "y.xlsx"]
    assert labels("1/a/x.xlsx", "2/a/x.xlsx", "y.xlsx") == [
        "1/a/x.xlsx", "2/a/x.xlsx", "y.xlsx"]
    # 同じファイルを2通りの書き方で渡しても、長いパスにはしない
    assert labels("x.xlsx", str(tmp_path / "x.xlsx")) == ["x.xlsx", "x.xlsx"]


def test_same_sheet_name_in_other_files_is_told_apart():
    old = [ng("a"), ng("b"), ng("c")]
    d = core.diff_ngs(old, [ng("a")])
    assert (d.n_fixes, d.common_count, d.source_note) == (2, 1, None)
    # 全部直ると、新しい側には列の有無を示すものが無い
    d = core.diff_ngs(old, [])
    assert (d.n_fixes, d.source_note) == (3, None)


def test_old_report_without_the_column():
    d = core.diff_ngs([ng()], [ng("a")])
    assert (d.n_fixes, d.n_regressions, d.common_count) == (0, 0, 1)
    assert d.source_note == "missing_column"
    assert core.diff_ngs([ng()], [ng()]).source_note is None


def test_renamed_files_are_other_forms():
    d = core.diff_ngs([ng("10月.xlsx")], [ng("11月.xlsx")])
    assert (d.n_fixes, d.n_regressions) == (1, 1)
    assert d.source_note == "no_common_file"


def test_diff_command(tmp_path):
    a, b, old = (tmp_path / f"{n}_ng.csv" for n in "abc")
    core.save_ng_csv(a, [ng("10月.xlsx")], with_source=True)
    core.save_ng_csv(b, [ng("11月.xlsx")], with_source=True)
    core.save_ng_csv(old, [ng()])
    d = ngdiff.compare(a, b)
    assert d["source_note"] == "no_common_file"
    assert d["regression_records"][0]["source"] == "11月.xlsx"
    text = ngdiff.format_text(d)
    assert "別の帳票として" in text and "11月.xlsx / Sheet1: width" in text
    assert "「元ファイル」列が無い" in ngdiff.format_text(ngdiff.compare(old, b))
    d = ngdiff.compare(old, old)
    assert d["source_note"] is None and "注意: 片方" not in ngdiff.format_text(d)


def test_worst_sheets_are_split_by_file():
    s = core.summarize_ngs([ng("a"), ng("a", kind="NG1"), ng("b"), ng()])
    assert s.top_sheets() == [("a / Sheet1", 2), ("Sheet1", 1),
                              ("b / Sheet1", 1)]


def test_diff_window_tells_the_note():
    tkinter = pytest.importorskip("tkinter")
    try:
        root = tkinter.Tk()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    try:
        v = dashboard._DiffView(root, core.diff_ngs([ng()], [ng("a")]))
        assert "元ファイル" in v.lbl_source_note.cget("text")
        v = dashboard._DiffView(root, core.diff_ngs([], [ng("a")]))
        assert not hasattr(v, "lbl_source_note")
        assert "a / Sheet1" in v._first_list.get("1.0", "end")
    finally:
        root.destroy()
