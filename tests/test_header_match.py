# -*- coding: utf-8 -*-
"""header_match(見出しの照合方法)のテスト。

既定の "exact" では今までと結果が変わらないこと、"ignore_space" では
途中の空白類を無視して見出しが見つかることを確かめる。
"""

import json
import textwrap
from pathlib import Path

import pytest
from openpyxl import Workbook

from chozu import core
from chozu.check import check_messages
from chozu.preview import collect_traces

ROOT = Path(__file__).resolve().parents[1]
SAMPLE_XLSX = ROOT / "examples" / "realistic_sample.xlsx"
SAMPLE_TOML = ROOT / "examples" / "realistic_sample.toml"


def _toml(tmp_path, body: str, name="h.toml") -> Path:
    p = tmp_path / name
    p.write_text("[ini]\nschema_version = 4\n" + textwrap.dedent(body),
                 encoding="utf-8")
    return p


def _book(tmp_path, rows: list[list]) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    for r, row in enumerate(rows, start=1):
        for c, v in enumerate(row, start=1):
            if v is not None:
                ws.cell(r, c, v)
    p = tmp_path / "h.xlsx"
    wb.save(p)
    return p


ROWS = [
    ["表題"],
    ["1 .寸　法"],            # 半角・全角の空白
    ["幅", None, "8.5"],
    ["2.部\t品"],             # タブ
    ["数量", None, "3"],
    ["3.\n検査"],             # セル内改行
    ["時間", None, "30"],
]


def _profile(match: str = "", scan: bool = False) -> str:
    lines = ["[P]",
             'section_headers = [["1.寸法", 1], ["2.部品", 2], ["3.検査", 3]]']
    if match:
        lines.append(f'header_match = "{match}"')
    if scan:
        lines.append("scan_missing_sections = true")
    lines.append('''rules = [
  [],
  [ { mark = "幅", at = [0, 2], name = "w" } ],
  [ { mark = "数量", at = [0, 2], name = "q" } ],
  [ { mark = "時間", at = [0, 2], name = "t" } ],
]''')
    return "\n".join(lines) + "\n"


def _sections(xlsx, toml, profile="P"):
    rec = collect_traces(xlsx, profile, toml, which="all")[0]
    return rec, [(s["detected"], s["rescued"]) for s in rec["sections"]
                 if s["index"] > 0]


# ---- 照合 ----------------------------------------------------------------

def test_exact_is_default_and_unchanged(tmp_path):
    xlsx = _book(tmp_path, ROWS)
    toml = _toml(tmp_path, _profile())
    _rec, secs = _sections(xlsx, toml)
    assert secs == [(False, False)] * 3          # 途中の空白で見つからない
    assert core.load_profile(toml, "P").header_match == "exact"


def test_ignore_space_finds_headers(tmp_path):
    """半角・全角の空白、タブ、セル内改行を無視して見つかる。"""
    xlsx = _book(tmp_path, ROWS)
    toml = _toml(tmp_path, _profile("ignore_space"))
    rec, secs = _sections(xlsx, toml)
    assert secs == [(True, False)] * 3
    values = {r["name"]: r["value"] for r in rec["rules"]}
    assert values == {"w": "8.5", "q": "3", "t": "30"}
    # 見つかった見出しのセルは UNUSED に出ない
    assert [u["text"] for u in rec["unused"]] == ["表題"]


def test_found_by_match_is_not_rescued(tmp_path):
    """scan_missing_sections と併用しても、見つかった見出しは救済扱いにならない。"""
    rows = ROWS + [["4.備考"]]
    xlsx = _book(tmp_path, rows)
    toml = _toml(tmp_path, _profile("ignore_space", scan=True))
    _rec, secs = _sections(xlsx, toml)
    assert secs == [(True, False)] * 3


def test_scan_still_rescues_what_match_cannot_find(tmp_path):
    rows = [r[:] for r in ROWS]
    rows[3] = ["2.部品表"]                   # 空白ではない違い → 見つからない
    xlsx = _book(tmp_path, rows)
    toml = _toml(tmp_path, _profile("ignore_space", scan=True))
    rec, secs = _sections(xlsx, toml)
    assert secs == [(True, False), (False, True), (True, False)]
    values = {r["name"]: r["value"] for r in rec["rules"]}
    assert values["q"] == "3"


def test_first_occurrence_starts_the_section(tmp_path):
    rows = [["1 .寸法"], ["幅", None, "8.5"], ["1.寸 法"], ["幅", None, "9"]]
    xlsx = _book(tmp_path, rows)
    toml = _toml(tmp_path, '''\
        [P]
        header_match = "ignore_space"
        section_headers = [["1.寸法", 1]]
        rules = [[], [ { mark = "幅", at = [0, 2], name = "w" } ]]
        ''')
    rec, _ = _sections(xlsx, toml)
    sec1 = [s for s in rec["sections"] if s["index"] == 1][0]
    assert sec1["start_row"] == 1
    assert {r["name"]: r["value"] for r in rec["rules"]}["w"] == "8.5"


# ---- 設定の検証 ----------------------------------------------------------

def test_invalid_value_is_an_error(tmp_path):
    toml = _toml(tmp_path, '''\
        [P]
        header_match = "loose"
        section_headers = [["1.A", 1]]
        rules = [[], []]
        ''')
    with pytest.raises(core.ProfileError):
        core.load_profile(toml, "P")
    assert any(m[0] == "ERROR" and "header_match" in m[2]
               for m in check_messages(toml))


def test_collision_with_different_index_is_an_error(tmp_path):
    toml = _toml(tmp_path, '''\
        [P]
        header_match = "ignore_space"
        section_headers = [["1. A", 1], ["1.A", 2]]
        rules = [[], [], []]
        ''')
    with pytest.raises(core.ProfileError):
        core.load_profile(toml, "P")


def test_same_index_variants_are_fine(tmp_path):
    toml = _toml(tmp_path, '''\
        [P]
        header_match = "ignore_space"
        section_headers = [["1. A", 1], ["1.A", 1]]
        rules = [[], []]
        ''')
    assert core.load_profile(toml, "P").header_to_section == {"1.A": 1}


def test_collision_only_matters_under_ignore_space(tmp_path):
    toml = _toml(tmp_path, '''\
        [P]
        section_headers = [["1. A", 1], ["1.A", 2]]
        rules = [[], [], []]
        ''')
    core.load_profile(toml, "P")            # exact では別の見出し


@pytest.mark.parametrize("text,key", [
    ("1 .寸 法", "1.寸法"), ("1.\t寸\n法 ", "1.寸法"), (" 1.寸法 ", "1.寸法")])
def test_header_key(text, key):
    assert core.header_key(text, "ignore_space") == key
    assert core.header_key(" a b ", "exact") == "a b"


# ---- 同梱サンプル --------------------------------------------------------

def test_sample_finds_all_twelve_headers():
    """同梱サンプルは header_match で、4シート × 3見出しがすべて見つかる。"""
    if not SAMPLE_XLSX.exists():
        pytest.skip("examples/realistic_sample.* がありません")
    recs = collect_traces(SAMPLE_XLSX, "SPEC", SAMPLE_TOML, which="all")
    assert len(recs) == 4
    for rec in recs:
        secs = [(s["detected"], s["rescued"]) for s in rec["sections"]
                if s["index"] > 0]
        assert secs == [(True, False)] * 3, rec["sheet"]
        # 見出しのセルは UNUSED に出ない
        unused = {core.header_key(u["text"], "ignore_space") for u in rec["unused"]}
        assert not unused & {"1.寸法", "2.部品明細", "3.検査"}, rec["sheet"]


def test_sample_without_header_match_misses_eleven(tmp_path):
    """header_match を外すと、12個のうち11個が見つからない(このサンプルの前提)。"""
    if not SAMPLE_XLSX.exists():
        pytest.skip("examples/realistic_sample.* がありません")
    text = SAMPLE_TOML.read_text(encoding="utf-8").replace(
        'header_match = "ignore_space"\n', "")
    toml = tmp_path / "exact.toml"
    toml.write_text(text, encoding="utf-8")
    recs = collect_traces(SAMPLE_XLSX, "SPEC", toml, which="all")
    found = sum(s["detected"] for rec in recs for s in rec["sections"]
                if s["index"] > 0)
    assert found == 1
