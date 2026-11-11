# -*- coding: utf-8 -*-
"""コードレビューで見つかった不具合の回帰テスト。

どれも「テストは通るが、実際に動かすと黙って誤った結果になる」類のもの。
合成ブックだけを使い、実データ・社内固有の語は含めない。
"""

import os
import subprocess
import sys
import textwrap

import pytest

openpyxl = pytest.importorskip("openpyxl")

from chozu import core
from chozu.check import check_messages


def _write(tmp_path, toml_text, build, name="b.xlsx"):
    """設定TOMLと合成ブックを書き出して (xlsx, toml) を返す。"""
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent(toml_text), encoding="utf-8")
    wb = openpyxl.Workbook()
    build(wb)
    xlsx = tmp_path / name
    wb.save(xlsx)
    return xlsx, toml


# ---------------------------------------------------------------------------
# schema_version の読み取りが実行ごとに変わらないこと
# ---------------------------------------------------------------------------

def test_schema_version_ignores_rule_groups():
    params = {"rule_groups": {"g": {"rules": []}},
              "ini": {"schema_version": 4}}
    assert core.read_schema_version(params) == 4


def test_schema_version_falls_back_to_meta():
    assert core.read_schema_version({"ini": {}, "meta": {"schema_version": 4}}) == 4
    assert core.read_schema_version({"rule_groups": {}}) is None


@pytest.mark.parametrize("seed", ["0", "3", "7"])
def test_schema_version_is_stable_across_hash_seeds(seed):
    """文字列ハッシュの種を変えても同じ結果になること(以前は 0/3/7 で None)。"""
    code = ("from chozu.core import read_schema_version;"
            "print(read_schema_version({'ini':{'schema_version':4},"
            "'rule_groups':{'g':{}},'meta':{}}))")
    env = dict(os.environ, PYTHONHASHSEED=seed)
    out = subprocess.run([sys.executable, "-c", code], env=env,
                         capture_output=True, text=True, check=True)
    assert out.stdout.strip() == "4"
