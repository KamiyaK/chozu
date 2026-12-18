# -*- coding: utf-8 -*-
"""chozu init の雛形の質のテスト。

AI(そら)が AGENT_REFERENCE に従って設定を作ったとき、init の雛形が
ゴミセル(★ ? - - -)や値(P-01)までルールにし、ラベルの空白を固定で
写していたため、そのままでは使えなかった。その改善を確かめる。
"""

import tomllib
from pathlib import Path

import pytest

from chozu import cli, core, scaffold

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "examples" / "realistic_sample.xlsx"


@pytest.mark.parametrize("text,pattern", [
    ("品 番", r"品\s*番"),
    ("品\t\u3000番", r"品\s*番"),
    (" 発行日 ", "発行日"),
    ("試験 時間(分)", r"試験\s*時間\(分\)"),
])
def test_label_pattern(text, pattern):
    assert scaffold.label_pattern(text) == pattern


@pytest.mark.parametrize("text", ["★", "?", "- - -", "ー", "－", "※", "   "])
def test_symbol_only_is_low_priority(text):
    assert scaffold.low_priority_reason(text) is not None


@pytest.mark.parametrize("text", ["P-01", "P-02\t", "A-100", "12"])
def test_value_like_is_low_priority(text):
    assert scaffold.low_priority_reason(text) is not None


@pytest.mark.parametrize("text", ["幅", "品番", "φ", "Φ10", "No.", "試験時間(分)",
                                  "Width", "1日目"])
def test_real_labels_are_kept(text):
    """φ のような記号が本当にラベルの帳票もあるので、文字なら優先度は下げない。"""
    assert scaffold.low_priority_reason(text) is None


def _init(tmp_path, capsys) -> tuple[str, dict]:
    if not SAMPLE.exists():
        pytest.skip("examples/realistic_sample.xlsx がありません")
    out = tmp_path / "gen.toml"
    assert cli.main(["init", str(SAMPLE), "-o", str(out)]) == 0
    capsys.readouterr()
    text = out.read_text(encoding="utf-8")
    return text, tomllib.loads(text)


def test_sample_draft_comments_out_garbage(tmp_path, capsys):
    text, data = _init(tmp_path, capsys)
    marks = [r["mark"] for sec in data["NEW"]["rules"] for r in sec]
    # 有効なルールにゴミや値が残らない
    for bad in ("★", r"\?", r"P\-01", "ー"):
        assert bad not in marks
    # 捨てずに、コメントアウトで残す
    assert "優先度低" in text or "low priority" in text
    assert "# { mark = '★'" in text
    # ラベルの空白は \s* になっている
    assert r"品\s*番" in marks


def test_sample_draft_uses_header_match(tmp_path, capsys):
    """見出しの途中に空白がある帳票では、空白を除いた見出しと header_match を出す。"""
    _text, data = _init(tmp_path, capsys)
    prof = data["NEW"]
    assert prof.get("header_match") == "ignore_space"
    assert [h[0] for h in prof["section_headers"]] == ["1.寸法", "2.部品明細", "3.検査"]


def test_sample_draft_loads_and_finds_headers(tmp_path, capsys):
    from chozu.preview import collect_traces
    _text, _data = _init(tmp_path, capsys)
    toml = tmp_path / "gen.toml"
    core.load_profile(toml, "NEW")
    recs = collect_traces(SAMPLE, "NEW", toml, which="all")
    for rec in recs:
        secs = [s["detected"] for s in rec["sections"] if s["index"] > 0]
        assert all(secs), rec["sheet"]


def test_no_header_match_when_headers_have_no_spaces(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "1.寸法"
    ws["A2"] = "幅"
    ws["C2"] = 8.5
    xlsx = tmp_path / "plain.xlsx"
    wb.save(xlsx)
    out = tmp_path / "g.toml"
    assert cli.main(["init", str(xlsx), "-o", str(out)]) == 0
    assert "header_match" not in out.read_text(encoding="utf-8")
