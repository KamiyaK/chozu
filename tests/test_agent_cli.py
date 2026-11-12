# -*- coding: utf-8 -*-
"""エージェント向けCLI(機械可読な入出力)のテスト。

合成ブックだけを使い、実データ・社内固有の語は含めない。
"""

import json
import textwrap

import pytest

openpyxl = pytest.importorskip("openpyxl")

from chozu import cli, core


def _write(tmp_path, toml_text, build, name="b.xlsx"):
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent(toml_text), encoding="utf-8")
    wb = openpyxl.Workbook()
    build(wb)
    xlsx = tmp_path / name
    wb.save(xlsx)
    return xlsx, toml


def _run(capsys, *argv):
    """CLIを実行して (終了コード, 標準出力) を返す。"""
    code = cli.main([str(a) for a in argv])
    return code, capsys.readouterr().out


def _json(capsys, *argv):
    code, out = _run(capsys, *argv)
    return code, json.loads(out)


# ---------------------------------------------------------------------------
# D1: extract --format json
# ---------------------------------------------------------------------------

def test_extract_json_reports_coverage_ng_and_outputs(dataset, tmp_path,
                                                      capsys):
    xlsx, toml = dataset
    code, d = _json(capsys, "extract", xlsx, "TEST", "--toml", toml,
                    "--out-dir", tmp_path, "--workers", "1",
                    "--format", "json")
    assert code == 0                      # NGがあっても既定は0
    assert d["kind"] == "extract_result" and d["schema"] == 1
    assert d["profile"] == "TEST" and d["config"]["digest"]
    assert d["failed"] == []
    f = d["files"][0]
    assert (tmp_path / "output_TEST.csv").samefile(f["csv"])
    assert (tmp_path / "output_TEST_ng.csv").samefile(f["ng_csv"])
    assert f["sheets_done"] == 2 and f["sheets_skipped"] == 1
    cov = f["coverage"]
    assert cov["sheets_total"] == 2 and cov["sheets_clean"] == 1
    assert cov["required_filled"] < cov["required_total"]
    # NG_SHEET: 品番の値なし(NG2) と 2.検査が無い(NG1)
    assert f["ng"]["by_type"]["NG1"] == 1 and f["ng"]["by_type"]["NG2"] == 1
    assert f["ng"]["required"] == 2 == d["totals"]["ng_required"]
    assert f["ng"]["worst_sheets"][0]["sheet"] == "NG_SHEET"
    names = {i["name"] for i in f["ng"]["by_item"]}
    assert names == {"part_no", "test_time"}


def test_extract_json_flags_dead_and_ambiguous_rules(tmp_path, capsys):
    def build(wb):
        for i, title in enumerate(("S1", "S2")):
            ws = wb.active if i == 0 else wb.create_sheet()
            ws.title = title
            ws["A1"], ws["B1"] = "品番", f"P-{i}"
            ws["A2"], ws["B2"] = "材料", "SUS"
            ws["A3"], ws["B3"] = "材料", "Cu"
            ws["A4"], ws["B4"] = "余り", "x"
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["__none__", 1]]
        output_columns = [["0", ["品番", "材料", "無い"]], ["1", []]]
        rules = [[
          { mark = "品番", at = [0, 1], name = "pn" },
          { mark = "材料", at = [0, 1], name = "mat" },
          { mark = "存在しない", at = [0, 1], name = "ghost", required = false },
        ], []]
        ''', build)
    _, d = _json(capsys, "extract", xlsx, "T", "--toml", toml, "--out-dir",
                 tmp_path / "o", "--workers", "1", "--format", "json")
    st = d["files"][0]["stats"]
    assert st["attention"]["dead"] == ["ghost"]
    assert st["attention"]["ambiguous"] == ["mat"]
    assert st["attention"]["constant"] == ["mat"]
    rules = {r["name"]: r for r in st["rules"]}
    assert rules["mat"]["candidates"] == {"zero": 0, "one": 0, "many": 2,
                                          "max": 2}
    assert rules["mat"]["multi_sheets"] == ["S1", "S2"]
    assert rules["ghost"]["missing_sheets"] == ["S1", "S2"]
    assert rules["pn"]["flags"] == [] and "top_values" not in rules["pn"]
    # 同じ位置で繰り返し余っているセル
    spots = {s["a1"]: s for s in st["unused_spots"]}
    assert spots["A4"]["count"] == 2 and spots["B4"]["row_label"] == "余り"


def test_extract_json_no_stats(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    _, d = _json(capsys, "extract", xlsx, "TEST", "--toml", toml,
                 "--out-dir", tmp_path, "--workers", "1", "--no-stats",
                 "--format", "json")
    assert d["files"][0]["stats"] is None
    assert d["files"][0]["ng"]["required"] == 2


def test_extract_json_batch_and_merge(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    other = tmp_path / "copy.xlsx"
    other.write_bytes(xlsx.read_bytes())
    _, d = _json(capsys, "extract", xlsx, other, "TEST", "--toml", toml,
                 "--out-dir", tmp_path / "o", "--workers", "1",
                 "--format", "json")
    assert d["totals"]["files"] == 2 and d["totals"]["ng_required"] == 4
    for f in d["files"]:
        assert core.load_ng_csv(f["ng_csv"])       # 実在し、読める
    assert d["files"][0]["csv"] != d["files"][1]["csv"]

    _, d = _json(capsys, "extract", xlsx, other, "TEST", "--toml", toml,
                 "--out-dir", tmp_path / "m", "--workers", "1", "--merge",
                 "--format", "json")
    assert d["merged_csv"].endswith("output_TEST_merged.csv")
    assert all(f["csv"] == d["merged_csv"] for f in d["files"])
    assert len(core.load_ng_csv(d["merged_ng_csv"])) >= 4


def test_extract_json_reports_failed_files(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"not a workbook")
    code, d = _json(capsys, "extract", xlsx, broken, "TEST", "--toml", toml,
                    "--out-dir", tmp_path / "o", "--workers", "1",
                    "--format", "json")
    assert code == 1
    assert d["totals"]["failed"] == 1
    assert d["failed"][0]["source"].endswith("broken.xlsx")
    assert d["failed"][0]["error"]


def test_text_format_prints_nothing_to_stdout(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    code, out = _run(capsys, "extract", xlsx, "TEST", "--toml", toml,
                     "--out-dir", tmp_path, "--workers", "1")
    assert code == 0 and out == ""


def test_config_error_is_json_when_json_requested(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    code, d = _json(capsys, "extract", xlsx, "NOPE", "--toml", toml,
                    "--out-dir", tmp_path, "--format", "json")
    assert code == 1
    assert d["kind"] == "error" and d["error_type"] == "ProfileError"
    assert "NOPE" in d["message"]
    code, out = _run(capsys, "extract", xlsx, "NOPE", "--toml", toml,
                     "--out-dir", tmp_path)
    assert code == 1 and out == ""


# ---------------------------------------------------------------------------
# D5: --fail-on
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("fail_on, want", [
    (None, 0), ("ng", core.EXIT_NG), ("any", core.EXIT_NG)])
def test_fail_on_required_ng(dataset, tmp_path, capsys, fail_on, want):
    xlsx, toml = dataset
    extra = ["--fail-on", fail_on] if fail_on else []
    code, _ = _run(capsys, "extract", xlsx, "TEST", "--toml", toml,
                   "--out-dir", tmp_path, "--workers", "1", *extra)
    assert code == want


@pytest.mark.parametrize("fail_on, want", [("ng", 0), ("any", core.EXIT_NG)])
def test_fail_on_optional_ng_only(tmp_path, capsys, fail_on, want):
    def build(wb):
        wb.active["A1"], wb.active["B1"] = "品番", "P"
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["__none__", 1]]
        output_columns = [["0", ["品番", "任意"]], ["1", []]]
        rules = [[
          { mark = "品番", at = [0, 1], name = "pn" },
          { mark = "無い", at = [0, 1], name = "opt", required = false },
        ], []]
        ''', build)
    code, _ = _run(capsys, "extract", xlsx, "T", "--toml", toml,
                   "--out-dir", tmp_path / "o", "--workers", "1",
                   "--fail-on", fail_on)
    assert code == want
