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


# ---------------------------------------------------------------------------
# D4: check の指摘に固定のコードと、機械が読める修正案
# ---------------------------------------------------------------------------

from chozu import check


def _check_json(tmp_path, capsys, body):
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent(body), encoding="utf-8")
    _, d = _json(capsys, "check", toml, "--format", "json")
    return toml, d


_SHADOW = '''
    [ini]
    schema_version = 4
    [T]
    section_headers = [["__none__", 1]]
    output_columns = [["0", ["外径", "外径公差"]], ["1", []]]
    rules = [[
      { mark = "外径", at = [0, 1], name = "od" },
      { mark = "外径公差", at = [0, 1], name = "od_tol" },
    ], []]
    '''


def test_check_prefix_shadow_has_code_and_fix(tmp_path, capsys):
    toml, d = _check_json(tmp_path, capsys, _SHADOW)
    (m,) = d["messages"]
    assert m["level"] == "WARN" and m["code"] == "mark-prefix-shadow"
    assert (m["profile"], m["section"], m["rule_index"]) == ("T", 0, 0)
    assert m["rule"] == {"name": "od", "mark": "外径", "origin": "[T] rules"}
    assert m["fixes"] == [{"action": "set_rule_key", "key": "mark",
                           "old": "外径", "new": "外径$"}]
    # 修正案を機械的に当てると、指摘が消える
    fix = m["fixes"][0]
    text = toml.read_text(encoding="utf-8").replace(
        f'mark = "{fix["old"]}",', f'mark = "{fix["new"]}",')
    toml.write_text(text, encoding="utf-8")
    assert check.check_messages(toml) == []


def test_check_regex_findings_offer_fixes(tmp_path, capsys):
    _, d = _check_json(tmp_path, capsys, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["__none__", 1]]
        output_columns = [["0", ["a", "b"]], ["1", []]]
        rules = [[
          { mark = "[図|品]番", at = [0, 1], name = "a" },
          { mark = "特記事項*", at = [0, 1], name = "b" },
        ], []]
        ''')
    by_code = {m["code"]: m for m in d["messages"]}
    assert by_code["regex-pipe-in-class"]["fixes"] == [
        {"action": "set_rule_key", "key": "mark", "old": "[図|品]番",
         "new": "(図|品)番"}]
    star = by_code["regex-star-after-char"]["fixes"]
    assert [f["new"] for f in star] == ["特記事項.*", "特記事項\\*"]
    assert all(f["note"] for f in star)         # 候補が複数 → 違いを説明
    assert by_code["regex-star-after-char"]["rule"]["name"] == "b"


def test_check_typo_fixes_and_codes(tmp_path, capsys):
    _, d = _check_json(tmp_path, capsys, '''
        [T]
        section_headers = [["__none__", 1]]
        output_columns = [["0", ["a"]], ["1", []]]
        rules = [[
          { mark = "品番", at = [0, 1], name = "part_no", required = "c" },
        ], []]
        ignore_word = [[], []]
        zzz = 1
        [T.when.c]
        rule = "part_n"
        equals = "x"
        ''')
    by_code = {}
    for m in d["messages"]:
        by_code.setdefault(m["code"], []).append(m)
    assert by_code["schema-version-missing"][0]["fixes"] == [
        {"action": "set_key", "table": "ini", "key": "schema_version",
         "new": 4}]
    unknown = {m["message"]: m["fixes"] for m in by_code["unknown-key"]}
    assert [{"action": "rename_key", "old": "ignore_word",
             "new": "ignore_words"}] in unknown.values()
    assert [] in unknown.values()               # zzz には近い候補が無い
    # 読み込めない設定は、読み込みエラーの文言をそのまま返す(修正案なし)
    (load,) = by_code["profile-load"]
    assert load["level"] == "ERROR" and "part_n" in load["message"]
    assert load["fixes"] == [] and d["ok"] is False


def test_check_every_message_has_a_code(tmp_path, capsys):
    cases = ['''
        [ini]
        schema_version = 99
        ''', "[T\n", '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["h", 1]]
        output_columns = [["0", ["a", "a2", "a3"]], ["1", []]]
        rules = [[
          { mark = "x", at = [0, 1], name = "a" },
          { mark = "x", at = [0, 2], name = "a" },
          { mark = "y", at = ["F", 1, 2, 2], name = "a", mode = "range" },
        ], []]
        [T.when.unused]
        rule = "a"
        equals = ""
        ''', '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["h", 1]]
        rules = [[ { mark = "(", at = [0, 1], name = "a" } ], []]
        ''']
    seen = set()
    for i, body in enumerate(cases):
        sub = tmp_path / str(i)
        sub.mkdir()
        _, d = _check_json(sub, capsys, body)
        assert d["messages"], body
        for m in d["messages"]:
            assert m["code"], m
            assert isinstance(m["fixes"], list)
            seen.add(m["code"])
    assert {"schema-version-unsupported", "no-profiles", "toml-syntax",
            "name-duplicate-in-condition",
            "offset-open-start", "condition-unused",
            "condition-empty-compare", "profile-load"} <= seen
    code, d = _json(capsys, "check", tmp_path / "none.toml",
                    "--format", "json")
    assert code == 1 and d["messages"][0]["code"] == "file-not-found"


def test_check_messages_still_unpack_as_triples(tmp_path):
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent(_SHADOW), encoding="utf-8")
    msgs = check.check_messages(toml)
    (level, where, text), = msgs
    assert level == "WARN" and where == "[T] rules[0][0]" and "外径$" in text
    assert msgs[0] == ("WARN", where, text) and len(msgs[0]) == 3
    assert msgs[0].code == "mark-prefix-shadow"
    mine, others = check.split_by_profile(msgs, ["T"])
    assert mine[0].code == "mark-prefix-shadow" and others == []


def test_check_rule_origin_points_at_rule_group(tmp_path, capsys):
    """include したルールへの指摘は、出どころ(rule_groups)が分かる。"""
    _, d = _check_json(tmp_path, capsys, '''
        [ini]
        schema_version = 4
        [rule_groups.common]
        rules = [[
          { mark = "外径", at = [0, 1], name = "od" },
          { mark = "外径公差", at = [0, 1], name = "od_tol" },
        ]]
        [T]
        section_headers = [["__none__", 1]]
        include = ["common"]
        rules = [[], []]
        ''')
    (m,) = [m for m in d["messages"] if m["code"] == "mark-prefix-shadow"]
    assert m["rule"]["origin"] == "[rule_groups.common] rules"


# ---------------------------------------------------------------------------
# D6: --suggest のニアミス候補をトレースJSONにも入れる
# ---------------------------------------------------------------------------

def _suggest_book(tmp_path):
    tmp_path.mkdir(parents=True, exist_ok=True)
    def build(wb):
        ws = wb.active
        ws.title = "S"
        ws["A1"], ws["B1"] = "品番", "P-1"
        ws["A2"], ws["B2"] = "外径寸法", 12    # 設定は "外径$"
        ws["A4"] = "1. 部品表"                # 設定は "1.部品"
    return _write(tmp_path, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0", ["品番", "外径"]], ["1.部品", ["幅"]]]
        rules = [[
          { mark = "品番", at = [0, 1], name = "pn" },
          { mark = "外径$", at = [0, 1], name = "od" },
        ], [
          { mark = "幅", at = [0, 1], name = "w" },
        ]]
        ''', build)


def _trace(tmp_path, capsys, xlsx, toml, *extra):
    out = tmp_path / "trace.jsonl"
    code, _ = _run(capsys, "preview", xlsx, "T", "--toml", toml, "--format",
                   "jsonl", "-o", out, *extra)
    assert code == 0
    return [json.loads(x) for x in
            out.read_text(encoding="utf-8").splitlines()]


def test_trace_json_carries_suggestions_when_asked(tmp_path, capsys):
    xlsx, toml = _suggest_book(tmp_path)
    (d,) = _trace(tmp_path, capsys, xlsx, toml, "--suggest")
    assert d["suggest"] is True
    rules = {r["name"]: r for r in d["rules"]}
    (s,) = rules["od"]["suggestions"]
    assert s["a1"] == "A2" and s["text"] == "外径寸法"
    assert s["proposed_mark"] == "外径$|外径寸法" and s["impact_count"] == 1
    assert s["impact"][0]["a1"] == "A2"
    assert "suggestions" not in rules["pn"]          # NG1 でないルールには無い
    (h,) = d["sections"][1]["suggestions"]
    assert h["a1"] == "A4" and h["similar_to"] == "1.部品"
    assert h["proposed_header"] == '["1. 部品表", 1],'
    assert "suggestions" not in d["sections"][0]


def test_trace_json_has_no_suggestions_by_default(tmp_path, capsys):
    xlsx, toml = _suggest_book(tmp_path)
    (d,) = _trace(tmp_path, capsys, xlsx, toml)
    assert "suggest" not in d
    assert all("suggestions" not in r for r in d["rules"])
    assert all("suggestions" not in s for s in d["sections"])


def test_trace_suggestion_fixes_the_ng(tmp_path, capsys):
    """提案された目印・見出しを設定に当てると、そのNGが消える。"""
    xlsx, toml = _suggest_book(tmp_path)
    (d,) = _trace(tmp_path, capsys, xlsx, toml, "--suggest")
    mark = {r["name"]: r for r in d["rules"]}["od"]["suggestions"][0]
    head = d["sections"][1]["suggestions"][0]
    text = toml.read_text(encoding="utf-8")
    text = text.replace('mark = "外径$"', f'mark = "{mark["proposed_mark"]}"')
    text = text.replace('section_headers = [["1.部品", 1]]',
                        'section_headers = [["1.部品", 1], '
                        + head["proposed_header"] + ']')
    toml.write_text(text, encoding="utf-8")
    (d2,) = _trace(tmp_path, capsys, xlsx, toml)
    rules = {r["name"]: r for r in d2["rules"]}
    assert rules["od"]["value"] == "12" and rules["od"]["ng"] is None
    assert d2["sections"][1]["detected"] is True


# ---------------------------------------------------------------------------
# D7: リファレンスの同梱と、実装との一致
# ---------------------------------------------------------------------------

import re
from pathlib import Path

import chozu
from chozu import guide

_DOC = Path("docs/AGENT_REFERENCE.md")


def test_bundled_reference_is_identical_to_docs():
    """同梱する写しは原本(docs/)と1バイトも違わない。

    docs/ を直したら、同じ内容を src/chozu/AGENT_REFERENCE.md にも置く。
    """
    if not _DOC.exists():
        pytest.skip("リポジトリの外で実行している")
    assert guide.path().read_bytes() == _DOC.read_bytes()


def test_reference_version_matches_package():
    m = re.search(r"^Version: (\S+)", guide.text(), re.M)
    assert m and m.group(1) == chozu.__version__


def test_agent_guide_command(capsys):
    code, out = _run(capsys, "agent-guide")
    assert code == 0 and out == guide.text()
    code, out = _run(capsys, "agent-guide", "--toc")
    assert out.splitlines()[4] == "5. CLI" and len(out.splitlines()) == 10
    code, out = _run(capsys, "agent-guide", "--section", "5")
    assert out.startswith("## 5. CLI\n") and "## 6." not in out
    assert not out.rstrip().endswith("---")
    code, out = _run(capsys, "agent-guide", "--path")
    assert Path(out.strip()).is_file()
    assert cli.main(["agent-guide", "--section", "99"]) == 1
    capsys.readouterr()


def _documented_flags():
    """5章の使い方から {コマンド: {--flag, ...}} を取り出す。"""
    block = re.search(r"## 5\. CLI\n\n```\n(.*?)```", guide.text(), re.S)
    out, cmd = {}, None
    for line in block.group(1).splitlines():
        m = re.match(r"chozu (\S+)", line)
        if m:
            cmd = m.group(1)
        out.setdefault(cmd, set()).update(re.findall(r"--[a-z][a-z-]*", line))
    return out


@pytest.mark.parametrize("cmd", ["extract", "preview", "check", "dump", "try",
                                 "diff", "formats", "init", "fmt",
                                 "agent-guide"])
def test_documented_flags_exist(cmd, capsys):
    """リファレンスに書いたオプションは、実際のコマンドが受け付ける。"""
    flags = _documented_flags()[cmd]
    with pytest.raises(SystemExit):
        cli.main([cmd, "--help"])
    helptext = capsys.readouterr().out
    missing = {f for f in flags if not re.search(re.escape(f) + r"\b", helptext)}
    assert not missing, f"{cmd}: リファレンスにあるが実装に無い: {missing}"


def test_every_check_code_is_documented():
    src = Path(check.__file__).read_text(encoding="utf-8")
    codes = set(re.findall(r'"([a-z]+(?:-[a-z]+)+)"', src))
    codes = {c for c in codes if not c.startswith(("utf-", "set-"))}
    assert "mark-prefix-shadow" in codes and len(codes) >= 15
    doc = guide.text()
    assert not {c for c in codes if f"`{c}`" not in doc}
    for action in set(re.findall(r'"action": "([a-z_]+)"', src)):
        assert f"`{action}`" in doc, action


def _keys(obj, out=None):
    """入れ子の辞書・リストに現れるキーを全部集める。"""
    out = set() if out is None else out
    if isinstance(obj, dict):
        for k, v in obj.items():
            out.add(k)
            _keys(v, out)
    elif isinstance(obj, list):
        for v in obj:
            _keys(v, out)
    return out


def test_every_json_key_is_documented(dataset, tmp_path, capsys):
    """実際に出力するJSONのキーは、すべてリファレンスに載っている。"""
    xlsx, toml = dataset
    other = tmp_path / "copy.xlsx"
    other.write_bytes(xlsx.read_bytes())
    docs = []
    _, d = _json(capsys, "extract", xlsx, other, "TEST", "--toml", toml,
                 "--out-dir", tmp_path / "m", "--workers", "1", "--merge",
                 "--format", "json")
    docs.append(d)
    _, d = _json(capsys, "extract", xlsx, "TEST", "--toml", toml, "--out-dir",
                 tmp_path / "a", "--workers", "1", "--format", "json")
    docs.append(d)
    old_ng = d["files"][0]["ng_csv"]
    docs += _dump_lines(capsys, xlsx, "TEST", "--toml", toml, "--rows", "1-12")
    docs.append(_json(capsys, "dump", xlsx, "--list")[1])
    docs.append(_json(capsys, "try", xlsx, "TEST", "--toml", toml, "--rule",
                      '{ mark = "品番$", at = [0, 1], name = "part_no" }',
                      "--replace", "part_no", "--format", "json")[1])
    new_ng = _ng_csv(tmp_path, "new", toml, xlsx, lambda t: t.replace(
        'mark = "幅"', 'mark = "幅は無い"'))
    docs.append(_json(capsys, "diff", old_ng, new_ng, "--format", "json")[1])
    docs.append(_json(capsys, "extract", xlsx, "NOPE", "--toml", toml,
                      "--format", "json")[1])
    docs.append(_json(capsys, "check", toml, "--format", "json")[1])
    xs, ts = _suggest_book(tmp_path / "s")
    docs += _trace(tmp_path, capsys, xs, ts, "--suggest")

    kinds = {d.get("kind") for d in docs}
    assert {"extract_result", "sheet_dump", "sheet_list", "try_result",
            "ng_diff", "error"} <= kinds
    text = guide.text()
    keys = set()
    for d in docs:
        _keys(d, keys)
    # by_type の中身(NG種別)はキーではなく値の分類
    keys -= {"NG1", "NG2", "NG11", "NG12", "UNUSED"}
    missing = sorted(k for k in keys
                     if f'"{k}"' not in text and f"`{k}`" not in text)
    assert not missing, f"リファレンスに無いキー: {missing}"


# ---------------------------------------------------------------------------
# リファレンス3章に書いた挙動が、実装どおりであること
# ---------------------------------------------------------------------------

def _extract_one(tmp_path, toml_text, build):
    xlsx, toml = _write(tmp_path, toml_text, build)
    res = core.extract_workbook(xlsx, "T", toml, workers=1)
    return res, dict(zip(core._csv_header(res.header_rows), res.rows[0]))


def test_ref_range_is_row_major_and_skips_empty(tmp_path):
    """range: at=[開始行,開始列,終了行,終了列](両端を含む相対位置)。
    行の中は区切りなしで連結、行と行の間だけ sep。空セルは飛ばす。
    ignore_words の語も値に入る。cleanup / value_replacements は掛からない。"""
    def build(wb):
        ws = wb.active
        ws["A1"] = "表"
        ws["B2"], ws["C2"] = "a", "b"
        ws["C3"] = "(c)"                 # B3 は空。括弧は剥がされない
        ws["B4"], ws["D4"] = "無視語", "範囲外"
        ws["B5"] = "次の行"              # 終了行より下
    _, row = _extract_one(tmp_path, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["__none__", 1]]
        ignore_words = [["無視語"], []]
        value_replacements = [["a", "X"]]
        rules = [[
          { mark = "表", at = [1, 1, 3, 2], name = "t", mode = "range", sep = "|" },
          { mark = "表", at = [1, 1, 3, 2], name = "d", mode = "range" },
        ], []]
        ''', build)
    assert row["t"] == "ab|(c)|無視語"
    assert row["d"] == "ab/(c)/無視語"          # sep の既定は "/"


def test_ref_section_header_is_exact_match_of_first_cell(tmp_path):
    """見出しは正規表現ではなく、行の先頭セルとの完全一致(正規化・前後の
    空白除去の後)。同じ番号の見出しが複数あれば最初の行から始まる。"""
    def build(wb):
        ws = wb.active
        ws["A1"], ws["B1"] = "品番", "P"
        ws["A3"] = "1.部品表"            # 前方一致では見出しにならない
        ws["A4"], ws["B4"] = "幅", "先"
        ws["B5"] = "1.部品"              # 行の先頭セルではない
        ws["A6"] = " １．部品 "          # 全角・空白つき → 一致する
        ws["A7"], ws["B7"] = "幅", "中"
        ws["A8"] = "1.部品"              # 2つ目 → 区切りにならない
        ws["A9"], ws["B9"] = "長さ", "後"
    res, row = _extract_one(tmp_path, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1], ["1\\\\.部.*", 1]]
        rules = [[
          { mark = "品番", at = [0, 1], name = "pn" },
        ], [
          { mark = "幅", at = [0, 1], name = "w" },
          { mark = "長さ", at = [0, 1], name = "len" },
        ]]
        ''', build)
    assert row["w"] == "中" and row["len"] == "後"
    unused = {n.pattern for n in res.ngs if n.ng_type == "UNUSED"}
    assert {"1.部品表", "幅", "先"} <= unused      # セクション0の余り
    assert "1.部品" not in unused                  # 見出しのセルは余りにしない


def test_ref_rule_groups_and_auto_labels(tmp_path):
    """rule_groups は rules(セクションごとのリスト)だけを持つ。取り込んだ
    ルールが先、プロファイル自身のルールが後。セクション名は自動で付く。"""
    def build(wb):
        ws = wb.active
        ws["A1"], ws["B1"] = "品番", "P"
        ws["A2"], ws["B2"] = "日付", "D"
        ws["A3"] = "1.部品"
        ws["A4"], ws["B4"] = "幅", "W"
    res, row = _extract_one(tmp_path, '''
        [ini]
        schema_version = 4
        [rule_groups.common]
        rules = [[ { mark = "品番", at = [0, 1], name = "pn" } ]]
        ignore_words = [["日付"]]
        [T]
        include = ["common"]
        section_headers = [["1.部品", 1], ["１．部品表", 1]]
        rules = [[
          { mark = "日付", at = [0, 1], name = "date", column = "発行日" },
        ], [
          { mark = "幅", at = [0, 1], name = "w" },
        ]]
        ''', build)
    # 各セクションの末尾に診断列が2つ付く
    head = core._csv_header(res.header_rows)
    assert head[1:] == ["pn", "発行日", "missing_info0", "missing_info1",
                             "w", "missing_info0", "missing_info1"]
    assert res.profile.section_names == ["0.概要", "1.部品"]
    # rule_groups の ignore_words は読まれない(rules だけ)
    assert res.profile.ignore_words[0] == set()


def test_ref_output_columns_only_renames(tmp_path):
    """output_columns は見出しを被せるだけ。並べ替えはできない。"""
    def build(wb):
        ws = wb.active
        ws["A1"], ws["B1"] = "品番", "P"
        ws["A2"], ws["B2"] = "幅", "W"
    res, row = _extract_one(tmp_path, '''
        [ini]
        schema_version = 4
        [T]
        section_headers = [["__none__", 1]]
        output_columns = [["概要", ["幅の列", "品番の列"]], ["他", []]]
        rules = [[
          { mark = "品番", at = [0, 1], name = "pn" },
          { mark = "幅", at = [0, 1], name = "w" },
        ], []]
        ''', build)
    assert row["幅の列"] == "P" and row["品番の列"] == "W"   # ルール順のまま
    assert res.profile.section_names == ["概要", "他"]


@pytest.mark.parametrize("name, src, want", [
    ("ja", "Ａ１ ｶﾞ　ｶﾅ ひら ①", "A1 ガ カナ ひら 1"),
    ("nfkc", "Ａ１ ｶﾞ", "A1 ガ"),
    ("casefold", "ＡBc", "abc"),
    ("none", "Ａ１　", "Ａ１　"),
])
def test_ref_text_normalize_strategies(name, src, want):
    from chozu import text_normalize
    assert text_normalize.available() == ["casefold", "ja", "nfkc", "none"]
    assert text_normalize.get(name)(src) == want


@pytest.mark.parametrize("src, want", [
    ("  x  ", "x"),
    ("(F0012)", "F0012"), ("（F0012）", "F0012"),
    ("(a)(b)", "(a)(b)"), ("[x]", "[x]"),
    ("A,A", "A"), ("A、B，A", "A,B"), ("A,B", "A,B"),
])
def test_ref_cleanup_steps(src, want):
    assert core.clean_value(src) == want


def test_ref_main_csv_layout(dataset):
    """本体CSV: 必須NGは値の欄に種別が入り、診断列に NG1 の項目名と余りセル。"""
    xlsx, toml = dataset
    res = core.extract_workbook(xlsx, "TEST", toml, workers=1)
    head = core._csv_header(res.header_rows)
    ng = next(r for r in res.rows if r[0] == "NG_SHEET")
    assert ng[head.index("品番")] == "NG2"
    assert ng[head.index("試験時間")] == "NG1"
    last = len(head) - 1 - head[::-1].index("missing_info0")
    assert ng[last] == "test_time"                 # 2.検査 の NG1 の name
    ok = next(r for r in res.rows if r[0] == "OK_SHEET")
    assert "NG1" not in ok and "NG2" not in ok
    opt = core.ExtractOptions(ng_placeholders=False)
    res = core.extract_workbook(xlsx, "TEST", toml, options=opt, workers=1)
    ng = next(r for r in res.rows if r[0] == "NG_SHEET")
    assert ng[head.index("品番")] == "" and ng[last] == "test_time"
