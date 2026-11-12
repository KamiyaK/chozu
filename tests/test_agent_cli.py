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


# ---------------------------------------------------------------------------
# D2: chozu dump
# ---------------------------------------------------------------------------

def _dump_lines(capsys, *argv):
    code, out = _run(capsys, "dump", *argv)
    assert code == 0
    return [json.loads(line) for line in out.splitlines()]


def test_dump_shows_what_chozu_sees(tmp_path, capsys):
    import datetime as dt

    def build(wb):
        ws = wb.active
        ws.title = "S"
        ws["A1"] = "品 番　ＡＢＣ"          # 全角英数 → 照合は半角で行われる
        ws["B1"] = 450                      # 450.0 ではなく "450"
        ws.cell(row=2, column=1, value=35).number_format = '0"mm"'
        ws["A3"] = dt.datetime(2026, 7, 1)
        ws["C5"] = "端"
    xlsx, _ = _write(tmp_path, "", build)
    (d,) = _dump_lines(capsys, xlsx, "--formats")
    assert d["kind"] == "sheet_dump" and d["sheet"] == "S"
    assert (d["last_row"], d["last_col"]) == (5, 3)
    cells = {c["a1"]: c for c in d["cells"]}
    assert cells["A1"]["text"] == "品 番 ABC"
    assert cells["A1"]["value"] == "品 番　ＡＢＣ"
    assert cells["B1"] == {"a1": "B1", "row": 1, "col": 2, "text": "450",
                           "type": "number"}
    assert cells["A2"]["fmt"] == '0"mm"' and cells["A2"]["format"] == "35mm"
    assert cells["A3"]["type"] == "date"
    assert cells["A3"]["date"] == "2026-07-01"
    assert "value" not in cells["C5"] and "type" not in cells["C5"]


def test_dump_values_agree_with_extraction(dataset, capsys):
    """dump が示す「各モードで取れる値」は、実際の抽出結果と一致する。"""
    xlsx, toml = dataset
    (d,) = _dump_lines(capsys, xlsx, "TEST", "--toml", toml,
                       "--sheet", "OK_SHEET")
    cells = {c["a1"]: c for c in d["cells"]}
    res = core.extract_workbook(xlsx, "TEST", toml, workers=1)
    row = dict(zip(core._csv_header(res.header_rows), res.rows[0]))
    assert row["発行日"] == cells["B1"]["date"]            # mode="date"
    assert row["品番"] == cells["B2"]["text"]              # mode="text"
    assert row["径(mm)"] == cells["C11"]["format"] == "φ12"  # mode="format"
    assert row["幅(mm)"] == cells["C9"]["text"] == "8.5"
    # セクション区切りも設定どおり
    secs = {s["name"]: s for s in d["sections"]}
    assert secs["1.部品"]["start_row"] == 7 and secs["1.部品"]["detected"]
    assert secs["2.検査"]["start_row"] == 15


def test_dump_sheet_selection_rows_and_skip(dataset, capsys):
    xlsx, toml = dataset
    lines = _dump_lines(capsys, xlsx, "TEST", "--toml", toml)
    assert [d["sheet"] for d in lines] == ["OK_SHEET", "NG_SHEET"]
    # 名前で指定すれば skip_sheets のシートも出す
    (d,) = _dump_lines(capsys, xlsx, "TEST", "--toml", toml,
                       "--sheet", "SKIP_ME", "--rows", "7-9")
    assert d["rows"] == {"from": 7, "to": 9}
    assert {c["row"] for c in d["cells"]} == {7, 8, 9}
    # 設定なしでも使える(セクションは出ない)
    lines = _dump_lines(capsys, xlsx)
    assert len(lines) == 3 and "sections" not in lines[0]


def test_dump_list_and_out_file(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    code, d = _json(capsys, "dump", xlsx, "TEST", "--toml", toml, "--list")
    assert code == 0 and d["kind"] == "sheet_list"
    assert d["sheets"] == [{"name": "OK_SHEET", "skipped": False},
                           {"name": "NG_SHEET", "skipped": False},
                           {"name": "SKIP_ME", "skipped": True}]
    out = tmp_path / "sub" / "dump.jsonl"
    code, stdout = _run(capsys, "dump", xlsx, "-o", out)
    assert code == 0 and stdout == ""
    assert len(out.read_text(encoding="utf-8").splitlines()) == 3


def test_dump_bad_arguments(dataset, capsys):
    xlsx, _ = dataset
    assert cli.main(["dump", str(xlsx), "--sheet", "無い"]) == 1
    assert cli.main(["dump", str(xlsx), "--rows", "x-3"]) == 1
    capsys.readouterr()


# ---------------------------------------------------------------------------
# D8: chozu try
# ---------------------------------------------------------------------------

def test_try_without_profile(dataset, capsys):
    xlsx, _ = dataset
    code, d = _json(capsys, "try", xlsx, "--mark", "試験時間", "--at", "0,2",
                    "--format", "json")
    assert code == 0 and d["kind"] == "try_result"
    r = d["result"]
    # OK_SHEET と SKIP_ME には在り、NG_SHEET には無い
    assert (r["sheets"], r["hits"], r["filled"]) == (3, 2, 2)
    assert r["top_values"] == [{"value": "30", "count": 2}]
    (bad,) = d["sheets"]
    assert bad["sheet"] == "NG_SHEET" and bad["status"] == "no_mark"


def test_try_result_matches_real_extraction(dataset, tmp_path, capsys):
    """try の結果は、同じルールを TOML に書いて抽出した結果と一致する。"""
    xlsx, toml = dataset
    rule = '{ mark = "材料", at = [0, 2], name = "mat1" }'
    _, d = _json(capsys, "try", xlsx, "TEST", "--toml", toml, "--rule", rule,
                 "--section", "1.部品", "--all-sheets", "--format", "json")
    tried = {s["sheet"]: s["value"] for s in d["sheets"]}
    assert d["section"] == "1.部品" and d["result"]["candidates"]["many"] == 2

    text = toml.read_text(encoding="utf-8")
    text = text.replace('"材料[]"]],', '"材料[]", "材料1"]],')
    text = text.replace(
        '{ mark = "材料", at = [0, 2], name = "material", occ = 2 },',
        '{ mark = "材料", at = [0, 2], name = "material", occ = 2 },\n'
        '        ' + rule + ',')
    toml2 = tmp_path / "with_rule.toml"
    toml2.write_text(text, encoding="utf-8")
    res = core.extract_workbook(xlsx, "TEST", toml2, workers=1)
    head = core._csv_header(res.header_rows)
    real = {row[0]: row[head.index("材料1")] for row in res.rows}
    assert tried == real and set(real.values()) == {"SUS304"}


def test_try_replace_compares_with_current_rule(dataset, capsys):
    xlsx, toml = dataset
    # 今の part_no は "品\s*番" → B2。目印を変えて取れなくする
    _, d = _json(capsys, "try", xlsx, "TEST", "--toml", toml, "--rule",
                 '{ mark = "品番$", at = [0, 1], name = "part_no" }',
                 "--replace", "part_no", "--format", "json")
    assert d["replaces"]["pattern"] == "品\\s*番"
    assert d["before"]["filled"] == 1 and d["result"]["filled"] == 0
    assert d["changes"] == {"gained": 0, "lost": 1, "changed": 0, "same": 1}
    by_sheet = {s["sheet"]: s for s in d["sheets"]}
    assert by_sheet["OK_SHEET"]["before"] == "ZZ-100"
    assert by_sheet["OK_SHEET"]["change"] == "lost"
    assert by_sheet["OK_SHEET"]["status"] == "no_mark"


def test_try_open_range_respects_section_like_real_rule(dataset, capsys):
    """設定の下で試すと、開放範囲("F")は既存のルールと同じ所で止まる。

    設定なしではシート末尾まで吸い込む ―― だから既存の設定に足すルールは
    プロファイルを渡して試す。
    """
    xlsx, toml = dataset
    rule = '{ mark = "特記事項", at = [0, 0, "F", 1], mode = "range" }'
    _, alone = _json(capsys, "try", xlsx, "--rule", rule, "--sheet",
                     "OK_SHEET", "--all-sheets", "--format", "json")
    _, within = _json(capsys, "try", xlsx, "TEST", "--toml", toml, "--rule",
                      rule, "--sheet", "OK_SHEET", "--all-sheets",
                      "--format", "json")
    res = core.extract_workbook(xlsx, "TEST", toml, workers=1)
    row = dict(zip(core._csv_header(res.header_rows), res.rows[0]))
    real = row["特記事項[]"].replace("\n", "/")     # 設定側は sep = "\n"
    assert within["sheets"][0]["value"] == real
    assert alone["sheets"][0]["value"].startswith(real + "/")
    assert "試験時間" in alone["sheets"][0]["value"]      # 別セクションまで


def test_try_text_output_and_errors(dataset, capsys):
    xlsx, toml = dataset
    code, out = _run(capsys, "try", xlsx, "TEST", "--toml", toml,
                     "--mark", "幅", "--at", "0,2", "--section", "1")
    assert code == 0 and "値が取れた 2" in out
    assert cli.main(["try", str(xlsx)]) == 1                 # ルールなし
    assert cli.main(["try", str(xlsx), "--rule", "{ mark = "]) == 1
    assert cli.main(["try", str(xlsx), "TEST", "--toml", str(toml), "--rule",
                     '{ mark = "x", at = [0, 1] }', "--replace", "nope"]) == 1
    assert cli.main(["try", str(xlsx), "TEST", "--toml", str(toml), "--rule",
                     '{ mark = "x", at = [0, 1] }', "--section", "9"]) == 1
    capsys.readouterr()


# ---------------------------------------------------------------------------
# D3: chozu diff
# ---------------------------------------------------------------------------

def _ng_csv(tmp_path, name, toml, xlsx, edit=None):
    """設定を(必要なら書き換えて)抽出し、_ng.csv のパスを返す。"""
    text = toml.read_text(encoding="utf-8")
    cfg = tmp_path / f"{name}.toml"
    cfg.write_text(edit(text) if edit else text, encoding="utf-8")
    run = core.run_extraction(xlsx, "TEST", cfg, out_dir=tmp_path / name,
                              workers=1)
    return run.ng_path


def test_diff_reports_fixes_and_regressions(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    old = _ng_csv(tmp_path, "old", toml, xlsx)
    # 幅の目印を壊す(悪化)。同時に品番を任意にする(必須NG2 → 任意NG12)
    new = _ng_csv(tmp_path, "new", toml, xlsx, lambda t: t.replace(
        'mark = "幅"', 'mark = "幅は無い"').replace(
        'name = "part_no" }', 'name = "part_no", required = false }'))
    code, d = _json(capsys, "diff", old, new, "--format", "json")
    assert code == 0 and d["kind"] == "ng_diff"
    assert d["same_config"] is False
    assert d["old"]["total"]["required"] == 2
    reg = {(r["sheet"], r["name"], r["ng_type"])
           for r in d["regression_records"] if r["ng_type"] != "UNUSED"}
    assert reg == {("OK_SHEET", "width", "NG1"), ("NG_SHEET", "width", "NG1"),
                   ("NG_SHEET", "part_no", "NG12")}
    fix = {(r["sheet"], r["name"], r["ng_type"]) for r in d["fix_records"]}
    assert ("NG_SHEET", "part_no", "NG2") in fix
    assert d["regressions"]["required"] == 2
    assert d["regressions"]["optional"] == 1 and d["fixes"]["required"] == 1
    items = {i["name"]: i for i in d["by_item"]}
    assert items["width"] == {"name": "width", "regressions": 2, "fixes": 0,
                              "net": 2}
    assert items["part_no"]["net"] == 0
    assert d["by_item"][0]["name"] == "width"       # 悪化の大きい項目が先頭


def test_diff_identical_and_fail_on(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    old = _ng_csv(tmp_path, "old", toml, xlsx)
    code, d = _json(capsys, "diff", old, old, "--format", "json",
                    "--fail-on", "regression")
    assert code == 0 and d["same_config"] is True
    assert d["regression_records"] == [] and d["fix_records"] == []
    assert d["common"] == sum(d["old"]["total"].values())

    worse = _ng_csv(tmp_path, "worse", toml, xlsx, lambda t: t.replace(
        'mark = "幅"', 'mark = "幅は無い"'))
    assert cli.main(["diff", str(old), str(worse),
                     "--fail-on", "regression"]) == core.EXIT_NG
    assert cli.main(["diff", str(worse), str(old),
                     "--fail-on", "regression"]) == 0       # 改善だけ
    assert cli.main(["diff", str(old), str(worse)]) == 0    # 既定は0
    out = capsys.readouterr().out
    assert "悪化した項目" in out and "width" in out


def test_diff_limit_and_missing_file(dataset, tmp_path, capsys):
    xlsx, toml = dataset
    old = _ng_csv(tmp_path, "old", toml, xlsx)
    worse = _ng_csv(tmp_path, "worse", toml, xlsx, lambda t: t.replace(
        'mark = "幅"', 'mark = "幅は無い"'))
    _, d = _json(capsys, "diff", old, worse, "--format", "json",
                 "--limit", "1")
    assert len(d["regression_records"]) == 1 and d["truncated"] is True
    assert d["regressions"]["required"] == 2        # 件数は切らない
    _, d = _json(capsys, "diff", old, worse, "--format", "json", "--all")
    assert d["truncated"] is False
    assert cli.main(["diff", str(old), str(tmp_path / "none.csv")]) == 1
    capsys.readouterr()
