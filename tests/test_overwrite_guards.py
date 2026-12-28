"""入力や結果が黙って消えないこと、report の文字コード。"""
import io
import json
import shutil
import sys
from pathlib import Path

import pytest

from chozu import cli, core, report, uihelpers

BOOK = Path("examples/realistic_sample.xlsx")
TOML = Path("examples/realistic_sample.toml")


@pytest.mark.parametrize("target", ["a.xlsx", "a.toml"])
@pytest.mark.parametrize("fmt", ["markdown", "json"])
def test_report_never_overwrites_its_input(tmp_path, target, fmt):
    book, toml = tmp_path / "a.xlsx", tmp_path / "a.toml"
    shutil.copy(BOOK, book)
    shutil.copy(TOML, toml)
    before = (tmp_path / target).read_bytes()
    with pytest.raises(core.ChozuError):
        report.main([str(book), "SPEC", "--toml", str(toml), "--format", fmt,
                     "-o", str(tmp_path / target)])
    assert (tmp_path / target).read_bytes() == before


def test_report_still_writes_elsewhere(tmp_path):
    out = tmp_path / "r.md"
    assert report.main([str(BOOK), "SPEC", "--toml", str(TOML),
                        "-o", str(out)]) == 0
    assert "chozu report" in out.read_text(encoding="utf-8")


def test_report_json_is_utf8_whatever_the_console(tmp_path, monkeypatch):
    toml = tmp_path / "a.toml"
    toml.write_text(TOML.read_text(encoding="utf-8").replace(
        '"width"', '"品名・①"'), encoding="utf-8")
    raw = io.BytesIO()
    monkeypatch.setattr(sys, "stdout", io.TextIOWrapper(raw, encoding="cp932"))
    assert report.main([str(BOOK), "SPEC", "--toml", str(toml),
                        "--format", "json", "--rules"]) == 0
    sys.stdout.flush()
    text = raw.getvalue().decode("utf-8")
    assert json.loads(text) and "品名・①" in text


@pytest.mark.parametrize("names", [
    ("p", "p_ng"), ("p_ng", "p"), ("p", "p_ng", "p_ng_ng"),
    ("p", "p_ng", "p_ng_2", "p_2")])
def test_batch_keeps_every_output(tmp_path, names, caplog):
    books = []
    for n in names:
        books.append(tmp_path / f"{n}.xlsx")
        shutil.copy(BOOK, books[-1])
    res = core.run_batch(books, "SPEC", TOML, out_dir=tmp_path / "o")
    paths = [p for pair in res.outputs.values() for p in pair]
    assert len(set(paths)) == 2 * len(names)
    assert len(list((tmp_path / "o").glob("*.csv"))) == 2 * len(names)
    # 本体CSVの場所にNGレポートが書かれていない(またはその逆)
    for main_csv, ng_csv in res.outputs.values():
        core.load_ng_csv(ng_csv, strict=True)
        with pytest.raises(core.ChozuError):
            core.load_ng_csv(main_csv, strict=True)
    assert "_2.csv" in caplog.text


def test_batch_names_are_unchanged_without_a_clash(tmp_path):
    books = [tmp_path / "p.xlsx", tmp_path / "q.xlsx"]
    for b in books:
        shutil.copy(BOOK, b)
    core.run_batch(books, "SPEC", TOML, out_dir=tmp_path / "o")
    assert sorted(p.name for p in (tmp_path / "o").glob("*.csv")) == [
        "output_SPEC_p.csv", "output_SPEC_p_ng.csv",
        "output_SPEC_q.csv", "output_SPEC_q_ng.csv"]


@pytest.mark.parametrize("names", [("p", "p_ng"), ("p_ng", "p"),
                                   ("p", "P_NG")])
def test_gui_tags_do_not_share_files(names):
    taken = []
    for n in names:
        taken.append(uihelpers.job_tag("SPEC", f"{n}.xlsx", taken))
    assert taken[0] == f"SPEC_{names[0]}" and taken[1] == f"SPEC_{names[1]}_2"


def replaced(caplog):
    lines = [r.getMessage() for r in caplog.records if "前の結果を上書き" in r.getMessage()]
    caplog.clear()
    return lines


def test_extract_says_when_it_replaces_earlier_results(tmp_path, caplog):
    caplog.set_level("INFO")
    args = ["extract", str(BOOK), "SPEC", "--toml", str(TOML), "--out-dir", str(tmp_path)]
    assert cli.main(args) == 0 and replaced(caplog) == []       # 初回は出さない
    (tmp_path / "output_SPEC.csv").write_text("手で直した", encoding="utf-8")
    assert cli.main(args) == 0                                  # 止めない。終了コードも同じ
    (line,) = replaced(caplog)
    assert "output_SPEC.csv / output_SPEC_ng.csv" in line and "--timestamp" in line
    assert str(tmp_path) not in line                            # フォルダの場所は出さない
    assert cli.main(args + ["--timestamp"]) == 0 and replaced(caplog) == []


def test_only_the_replaced_file_is_named(tmp_path, caplog):
    caplog.set_level("INFO")
    (tmp_path / "output_SPEC_ng.csv").write_text("x", encoding="utf-8")
    core.run_extraction(BOOK, "SPEC", TOML, out_dir=tmp_path)
    (line,) = replaced(caplog)
    assert "output_SPEC_ng.csv" in line and "output_SPEC.csv" not in line


@pytest.mark.parametrize("merge, lines", [(False, 2), (True, 1)])
def test_batch_says_so_too(tmp_path, caplog, merge, lines):
    caplog.set_level("INFO")
    books = [tmp_path / "a.xlsx", tmp_path / "b.xlsx"]
    for b in books:
        shutil.copy(BOOK, b)
    for want in (0, lines):                                     # 1回目は0行
        res = core.run_batch(books, "SPEC", TOML, out_dir=tmp_path / "o", merge=merge)
        assert not res.failed and len(replaced(caplog)) == want


def test_replaced_file_is_named_even_if_the_second_write_fails(tmp_path, caplog, monkeypatch):
    caplog.set_level("INFO")
    core.run_extraction(BOOK, "SPEC", TOML, out_dir=tmp_path)

    def deny(*a, **k):
        raise PermissionError("open in Excel")
    monkeypatch.setattr(core, "save_ng_csv", deny)
    with pytest.raises(PermissionError):
        core.run_extraction(BOOK, "SPEC", TOML, out_dir=tmp_path)
    (line,) = replaced(caplog)
    assert "output_SPEC.csv" in line and "output_SPEC_ng.csv" not in line
