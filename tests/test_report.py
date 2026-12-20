# -*- coding: utf-8 -*-
"""chozu report: 値・名前・設定の中身を出さないこと(このコマンドの約束)。"""

import json
from pathlib import Path

import pytest

from chozu import cli, report

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "examples" / "realistic_sample.xlsx"
TOML = ROOT / "examples" / "realistic_sample.toml"


def _run(capsys, *args):
    assert cli.main(["report", *args]) == 0
    return capsys.readouterr().out


@pytest.fixture()
def secrets():
    """出てはいけない文字列: シート名・ファイル名・項目名・見出し・セルの値。"""
    from chozu import core
    reader = core.WorkbookReader(XLSX, need_formats=False)
    words = set(reader.sheet_names) | {XLSX.name, TOML.name, "SPEC"}
    prof = core.load_profile(TOML, "SPEC")
    words |= {r.name for sec in prof.rules for r in sec}
    words |= {"8.5", "35"}                      # サンプルの値
    return words


def test_markdown_has_no_names_or_values(capsys, secrets):
    out = _run(capsys, str(XLSX), "--toml", str(TOML))
    for w in secrets:
        assert w not in out, w
    assert "NG2 2" in out and "UNUSED 49" in out
    assert "| sheets | 4 |" in out


def test_json_has_no_names_or_values(capsys, secrets):
    out = _run(capsys, str(XLSX), "--toml", str(TOML), "--format", "json")
    rec = json.loads(out)
    secrets = secrets - {"kind"}     # JSON のキー名と同じ語(サンプルの項目名にもある)
    assert rec["kind"] == "report"
    assert rec["extraction"]["ng"]["NG2"] == 2
    for w in secrets:
        assert w not in out, w


def test_rules_flag_adds_field_names_only(capsys):
    out = _run(capsys, str(XLSX), "--toml", str(TOML), "--rules")
    assert "| width | 1 |" in out
    assert "8.5" not in out
    assert "--rules" in out          # 項目名を含むことを最後に書く


def test_environment_only(capsys):
    out = _run(capsys)
    assert "python-calamine" in out and "Workbook" not in out


def test_profile_required_when_several(tmp_path):
    toml = tmp_path / "two.toml"
    toml.write_text(TOML.read_text(encoding="utf-8")
                    + '\n[OTHER]\nsection_headers = [["1.A", 1]]\nrules = [[], []]\n',
                    encoding="utf-8")
    rep = report.build_report(XLSX, None, toml)
    assert rep["extraction"] == {"skipped": "profile"}


def test_config_codes_not_messages(tmp_path):
    toml = tmp_path / "w.toml"
    toml.write_text('[ini]\nschema_version = 4\n[T]\nsection_headers = [["1.A", 1]]\n'
                    'rules = [[], [ { mark = \'[図|品]番\', at = [0, 1], name = "secret_field" } ]]\n',
                    encoding="utf-8")
    rep = report.build_report(None, None, toml)
    assert rep["config"]["codes"].get("regex-pipe-in-class") == 1
    assert "secret_field" not in json.dumps(rep)


def test_nothing_leaks_to_stderr_either(capsys, tmp_path):
    """画面(標準エラー)にも、シート名・項目名・値が出ないこと。

    申告(日付の変換)が出る帳票で試す。申告のログにはルール名が入るため。
    """
    import datetime
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "秘密シート"
    ws["A1"] = "1.仕様"
    ws["A2"], ws["B2"] = "納期", 46113          # 日付の書式が無い数値 → 申告
    ws["A3"], ws["B3"] = "検査日", True          # 日付にできない → 申告
    xlsx = tmp_path / "社外秘.xlsx"
    wb.save(xlsx)
    toml = tmp_path / "c.toml"
    toml.write_text('''[ini]
schema_version = 4
[T]
section_headers = [["1.仕様", 1]]
rules = [[], [
  { mark = "納期", at = [0, 1], name = "secret_due", mode = "date" },
  { mark = "検査日", at = [0, 1], name = "secret_insp", mode = "date" },
]]
''', encoding="utf-8")
    assert cli.main(["report", str(xlsx), "--toml", str(toml)]) == 0
    cap = capsys.readouterr()
    both = cap.out + cap.err
    assert "date-from-number 1" in cap.out          # 申告は件数として出る
    for w in ("秘密シート", "社外秘", "secret_due", "secret_insp", "46113",
              "2026-04-01", "納期", "検査日"):
        assert w not in both, w
    assert "1 " in cap.err                          # 進み具合(シート数)は標準エラーへ


def test_out_file_is_utf8(capsys, tmp_path):
    out = tmp_path / "report.md"
    assert cli.main(["report", str(XLSX), "--toml", str(TOML), "-o", str(out)]) == 0
    cap = capsys.readouterr()
    assert cap.out == ""                            # 本文はファイルだけ
    text = out.read_text(encoding="utf-8")
    assert "### chozu report" in text
    assert "含まれていません" in text and "This report contains no" in text


@pytest.mark.parametrize("case", ["broken-toml", "wrong-profile", "missing-xlsx",
                                  "missing-toml"])
def test_failures_stay_inside_the_report(capsys, tmp_path, case):
    """よくある失敗でも、トレースバック(パスが入る)を出さず、報告に収める。"""
    xlsx, toml, args = str(XLSX), str(TOML), []
    if case == "broken-toml":
        bad = tmp_path / "secret_cfg.toml"
        bad.write_text("broken = [", encoding="utf-8")
        toml = str(bad)
    elif case == "wrong-profile":
        args = ["NOPE"]
    elif case == "missing-xlsx":
        xlsx = str(tmp_path / "secret_book.xlsx")
    else:
        toml = str(tmp_path / "secret_cfg.toml")
    assert cli.main(["report", xlsx, *args, "--toml", toml]) == 0
    cap = capsys.readouterr()
    both = cap.out + cap.err
    assert "Traceback" not in both
    for w in ("secret_cfg", "secret_book", str(tmp_path)):
        assert w not in both, w
    assert "### chozu report" in cap.out


def test_hint_when_arguments_missing(capsys):
    _run(capsys)  # 引数なし
    # _run が読み終えているので、もう一度実行して標準エラーを見る
    assert cli.main(["report"]) == 0
    assert "--toml" in capsys.readouterr().err


def test_parallel_extraction_leaks_nothing(capfd, tmp_path):
    """シートが多いと並列で抽出する。子プロセスからも何も漏れないこと。"""
    from openpyxl import Workbook
    wb = Workbook()
    for i in range(70):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = f"秘密{i:02d}"
        ws["A1"] = "1.仕様"
        ws["A2"], ws["B2"] = "納期", 46113
    xlsx = tmp_path / "many.xlsx"
    wb.save(xlsx)
    toml = tmp_path / "c.toml"
    toml.write_text('''[ini]
schema_version = 4
[T]
section_headers = [["1.仕様", 1]]
rules = [[], [ { mark = "納期", at = [0, 1], name = "secret_due", mode = "date" } ]]
''', encoding="utf-8")
    assert cli.main(["report", str(xlsx), "--toml", str(toml)]) == 0
    cap = capfd.readouterr()        # 子プロセスの出力も拾うため fd ごと見る
    assert "date-from-number 70" in cap.out
    for w in ("秘密", "secret_due", "46113"):
        assert w not in cap.out + cap.err, w


def test_missing_files_are_named_as_such(capsys, tmp_path):
    xlsx = tmp_path / "typo_book.xlsx"
    toml = tmp_path / "typo_cfg.toml"
    assert cli.main(["report", str(xlsx), "--toml", str(toml)]) == 0
    cap = capsys.readouterr()
    assert "| open error | not-found |" in cap.out
    assert cap.out.count("not-found") == 2          # 帳票と設定の両方
    assert "見つかりません" in cap.err or "not found" in cap.err
    for w in ("typo_book", "typo_cfg", str(tmp_path)):
        assert w not in cap.out + cap.err, w
