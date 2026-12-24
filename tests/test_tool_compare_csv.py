# -*- coding: utf-8 -*-
"""tools/compare_csv.py: 違いを数え、名前や値は出さないこと。"""
import csv
import importlib.util
import os
from pathlib import Path

import pytest

from chozu import core

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location(
    "compare_csv", ROOT / "tools" / "compare_csv.py")
tool = importlib.util.module_from_spec(spec)
spec.loader.exec_module(tool)

HEAD = ["シート名", "図番", "価格", "幅", "missing_info0"]


def write(path, *rows, head=HEAD, age=0):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([head, *rows])
    os.utime(path, (1_000_000 - age, 1_000_000 - age))
    return str(path)


@pytest.fixture
def pair(tmp_path):
    old = write(tmp_path / "秘密の前.csv",
                ["S1", "ZZ-1", "1,000", "NG2", "あ"], ["S2", "ZZ-2", "5", "8", ""],
                age=10)
    new = write(tmp_path / "秘密の後.csv",
                ["S1", "ZZ-1", "1,000,000", "7", "い"], ["S2", "ZZ-9", "5", "", ""])
    return old, new


def test_counts_by_kind_without_names(pair, capsys):
    assert tool.main(list(pair)) == 1
    out = capsys.readouterr().out
    assert "違うセル: 4" in out
    for kind in tool.KINDS:
        assert f"{kind}: 1(列 1, シート 1)" in out
    for secret in ("秘密", "S1", "ZZ", "1,000", "図番", "注意"):
        assert secret not in out
    tool.main([*pair, "--show"])
    assert "'1,000' → '1,000,000'" in capsys.readouterr().out


def test_order_of_arguments_does_not_change_the_total(pair, capsys):
    assert tool.main(list(reversed(pair))) == 1
    out = capsys.readouterr().out
    assert "違うセル: 4" in out and "桁区切りの違い: 1" in out
    assert "逆でないか" in out


def test_real_output_is_the_same(tmp_path, capsys):
    ex = ROOT / "examples" / "realistic_sample"
    runs = [core.run_batch([f"{ex}.xlsx"], "SPEC", f"{ex}.toml", tmp_path / n,
                           merge=True) for n in "ab"]
    assert tool.main([str(r.merged_csv) for r in runs]) == 0
    assert "→ 同じです" in capsys.readouterr().out
    # NG レポートや同じファイルは断る(ファイル名は出さない)
    assert tool.main([str(r.merged_ng) for r in runs]) == 2
    assert tool.main([str(runs[0].merged_csv)] * 2) == 2
    assert tool.main([str(tmp_path / "無い.csv"), str(runs[0].merged_csv)]) == 2
    err = capsys.readouterr().err
    assert "NG レポート" in err and "同じファイル" in err
    assert "無い.csv" not in err and "merged" not in err


def test_nothing_in_common_is_not_called_the_same(tmp_path, capsys):
    a = write(tmp_path / "a.csv", ["S1", "x", "", "", ""])
    b = write(tmp_path / "b.csv", ["T1", "x", "", "", ""])
    assert tool.main([a, b]) == 1
    out = capsys.readouterr().out
    assert "同じです" not in out and "共通するシートか列がありません" in out
