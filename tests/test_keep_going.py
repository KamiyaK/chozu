# -*- coding: utf-8 -*-
"""書き出せないファイルがあっても続けるか、別のブックの結果を消さないか。"""
import dataclasses
import shutil
from pathlib import Path

import openpyxl
import pytest

from chozu import core, preview

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "examples" / "realistic_sample.xlsx"
TOML = ROOT / "examples" / "realistic_sample.toml"


@pytest.fixture
def books(tmp_path):
    out = [tmp_path / f"{n}.xlsx" for n in "abc"]
    for p in out:
        shutil.copy(SAMPLE, p)
    return out


def test_one_locked_output_does_not_stop_the_rest(books, tmp_path):
    out = tmp_path / "o"
    (out / "output_SPEC_b.csv").mkdir(parents=True)     # 開けない出力先
    res = core.run_batch(books, "SPEC", TOML, out)
    assert [p.name for p, _ in res.succeeded] == ["a.xlsx", "c.xlsx"]
    assert [p.name for p, _ in res.failed] == ["b.xlsx"]
    assert "書き出せませんでした" in res.failed[0][1]
    assert set(res.outputs) == {books[0], books[2]}
    assert (out / "output_SPEC_c.csv").is_file()
    assert core.main([*map(str, books), "SPEC", "--toml", str(TOML),
                      "--out-dir", str(out)]) == 1


@pytest.mark.parametrize("blocked", ["", "_ng"])
def test_merged_result_is_saved_under_another_name(books, tmp_path, blocked):
    good = core.run_batch(books, "SPEC", TOML, tmp_path / "good", merge=True)
    out = tmp_path / "o"
    (out / f"output_SPEC_merged{blocked}.csv").mkdir(parents=True)
    with pytest.raises(core.ChozuError, match="別の名前で保存しました"):
        core.run_batch(books, "SPEC", TOML, out, merge=True)
    spare = [p for p in out.glob("output_SPEC_merged_2*.csv")]
    assert sorted(p.read_bytes() for p in spare) == sorted(
        p.read_bytes() for p in (good.merged_csv, good.merged_ng))


def test_previews_of_another_book_are_kept(books, tmp_path):
    out = tmp_path / "p"
    a, b, _ = books

    def build(book):
        return preview.build_previews(book, "SPEC", TOML, which="all",
                                      out_dir=out)

    first = build(a)
    before = {p: p.read_bytes() for p in first}
    second = build(b)
    assert all(p.name.startswith("preview_SPEC_b_") for p in second)
    assert not set(first) & set(second)
    assert {p: p.read_bytes() for p in first} == before
    # 作り直しは、それぞれ自分の分だけを上書きする
    assert build(a) == first and build(b) == second
    # 別フォルダの同じ名前のブックも区別する
    (tmp_path / "x").mkdir()
    third = build(shutil.copy(b, tmp_path / "x" / "b.xlsx"))
    assert all(p.name.startswith("preview_SPEC_b_2_") for p in third)
    # フォルダの場所は書かない
    assert str(tmp_path) not in first[0].read_text(encoding="utf-8")


def test_old_previews_without_the_mark_are_replaced(books, tmp_path):
    out = tmp_path / "p"
    made = preview.build_previews(books[0], "SPEC", TOML, which="all",
                                  out_dir=out)
    for p in made:
        p.write_text("<html>古い版</html>", encoding="utf-8")
    assert preview.build_previews(books[1], "SPEC", TOML, which="all",
                                  out_dir=out) == made


def test_edited_profile_is_used_in_parallel(tmp_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for i in range(70):
        ws = wb.create_sheet(f"S{i}")
        ws["A1"], ws["B1"] = "幅", i
    wb.save(tmp_path / "many.xlsx")
    toml = tmp_path / "c.toml"
    toml.write_text('[ini]\nschema_version = 4\n[P]\nsection_headers = [["1.寸法", 1]]\n'
                    'rules = [[{ mark = "幅", at = [0, 1], name = "w" }], []]\n',
                    encoding="utf-8")
    profile = dataclasses.replace(core.load_profile(toml, "P"),
                                  skip_sheets=frozenset({"S0"}),
                                  value_replacements=(
                                      (__import__("re").compile("^"), "x"),))

    def rows(workers):
        return core.extract_workbook(tmp_path / "many.xlsx", profile,
                                     workers=workers).rows

    assert rows(2) == rows(1)
    assert rows(2)[0][:2] == ["S1", "x1"]
