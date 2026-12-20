# -*- coding: utf-8 -*-
"""tools/count_range_overflow.py: 件数だけを出し、名前や値を出さないこと。"""

import importlib.util
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "examples" / "realistic_sample.xlsx"
TOML = ROOT / "examples" / "realistic_sample.toml"

spec = importlib.util.spec_from_file_location(
    "count_range_overflow", ROOT / "tools" / "count_range_overflow.py")
tool = importlib.util.module_from_spec(spec)
spec.loader.exec_module(tool)


def test_counts_on_sample():
    res = tool.count([str(XLSX)], str(TOML), "SPEC")
    assert res["rules"] == 3            # 部品明細の3列(終わりの行が数字)
    assert res["seen"] == 12            # 4シート × 3ルール
    assert res["cats"]["空行"] == 11
    assert res["cats"]["文字あり"] == 1  # 仕様_B202 の明細の下の注記
    assert res["runs"]["1行"] == 1


def test_output_has_no_names_or_values(capfd, tmp_path):
    from chozu import core
    reader = core.WorkbookReader(XLSX, need_formats=False)
    prof = core.load_profile(TOML, "SPEC")
    secrets = set(reader.sheet_names) | {XLSX.name, TOML.name, "SPEC", "要確認"}
    secrets |= {r.name for sec in prof.rules for r in sec}
    assert tool.main([str(XLSX), "--toml", str(TOML)]) == 0
    cap = capfd.readouterr()
    for w in secrets - {"kind"}:
        assert w not in cap.out + cap.err, w
    assert "| 文字あり | 1 |" in cap.out


@pytest.mark.parametrize("case", ["missing-xlsx", "broken-toml"])
def test_failures_stay_quiet(capfd, tmp_path, case):
    xlsx, toml = str(XLSX), str(TOML)
    if case == "missing-xlsx":
        xlsx = str(tmp_path / "secret_book.xlsx")
    else:
        bad = tmp_path / "secret_cfg.toml"
        bad.write_text("broken = [", encoding="utf-8")
        toml = str(bad)
    tool.main([xlsx, "--toml", toml, "--profile", "SPEC"])
    cap = capfd.readouterr()
    both = cap.out + cap.err
    assert "Traceback" not in both
    for w in ("secret_book", "secret_cfg", str(tmp_path)):
        assert w not in both, w


def _load(name):
    s = importlib.util.spec_from_file_location(name, ROOT / "tools" / f"{name}.py")
    m = importlib.util.module_from_spec(s)
    s.loader.exec_module(m)
    return m


@pytest.mark.parametrize("name,extra", [
    ("count_range_overflow", ["--toml", str(TOML)]),
    ("count_format_notices", []),
])
def test_missing_paths_say_so(capfd, tmp_path, name, extra):
    """パスを打ち間違えたら、0件で処理したふりをせず、見つからないと言って止まる。"""
    mod = _load(name)
    assert mod.main([str(tmp_path / "typo_book.xlsx"), *extra]) == 2
    cap = capfd.readouterr()
    assert "見つからない" in cap.err and cap.out == ""
    assert "typo_book" not in cap.err + cap.out
