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
                    + "\n[OTHER]\nsection_headers = []\nrules = [[]]\n", encoding="utf-8")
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
