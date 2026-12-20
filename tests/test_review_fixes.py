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


# ---------------------------------------------------------------------------
# ヘッダとデータの列数が食い違う設定は読み込み時に止める
# ---------------------------------------------------------------------------

def _simple_book(wb):
    ws = wb.active
    ws["A1"] = "品番"
    ws["B1"] = "X1"
    ws["A3"] = "1.部品"
    ws["A4"] = "幅"
    ws["B4"] = 5


def test_output_columns_count_mismatch_is_error(tmp_path):
    """列見出しがルールより少ないと、値が隣の見出しの下へずれていた。"""
    _xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["品番"]], ["1.部品", ["幅"]]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" },
            { mark = "発行", at = [0, 1], name = "dt", required = false } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
        ]
        ''', _simple_book)
    with pytest.raises(core.ProfileError, match="output_columns"):
        core.load_profile(toml, "P")
    # check でも同じ指摘がエラーとして出ること
    assert any(level == "ERROR" and "output_columns" in text
               for level, _where, text in check_messages(toml))


def test_output_columns_ignores_consume_only_rules(tmp_path):
    """output = false のルールは列を作らないので、数に含めない。"""
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["品番"]], ["1.部品", ["幅"]]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" },
            { mark = "承認", at = [0, 1], name = "ap", output = false } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
        ]
        ''', _simple_book)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert len(core._csv_header(res.header_rows)) == len(res.rows[0])


def test_more_rule_groups_than_sections_is_error(tmp_path):
    """余ったグループは評価されないのに見出しだけ出来て、列がずれていた。"""
    _xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
          [ { mark = "径", at = [0, 1], name = "d" } ],
        ]
        ''', _simple_book)
    with pytest.raises(core.ProfileError, match="グループ数"):
        core.load_profile(toml, "P")


@pytest.mark.parametrize("columns", [
    '',                                                       # 自動生成
    'output_columns = [["0.概要", ["品番"]], ["1.部品", ["幅"]]]',  # 明示
])
def test_header_and_rows_have_same_width(tmp_path, columns):
    xlsx, toml = _write(tmp_path, f'''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        {columns}
        rules = [
          [ {{ mark = "品番", at = [0, 1], name = "pn" }} ],
          [ {{ mark = "幅", at = [0, 1], name = "w" }} ],
        ]
        ''', _simple_book)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    header = core._csv_header(res.header_rows)
    assert all(len(row) == len(header) for row in res.rows)
    assert dict(zip(header, res.rows[0]))["w" if not columns else "幅"] == "5"


# ---------------------------------------------------------------------------
# 表示形式の丸めが Excel の表示と一致すること
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("raw, fmt, want", [
    # ちょうど半分の値。Excel は四捨五入、float の書式化は偶数丸め。
    (10.25, '0.0', "10.3"),
    (0.125, '0.00', "0.13"),
    (2.5, '0"mm"', "3mm"),
    (3.5, '0"mm"', "4mm"),
    (1.005, '0.00', "1.01"),          # 2進では 1.00499… になる値
    (0.285, '0.00', "0.29"),
    (8.345, '0.00"mm"', "8.35mm"),
    (-10.25, '0.0', "-10.3"),         # 負数は絶対値で四捨五入
    (0.125, '0.0%', "12.5%"),
    (0.0005, '0.0%', "0.1%"),
    (1234.5, '#,##0', "1,235"),
    # 計算結果の端数は Excel と同じく有効15桁で見る
    (8.345000000000001, '0.00', "8.35"),
    # 既存の挙動は変わらない
    (8.5, '0.00"mm"', "8.50mm"),
    (1234567, '#,##0"個"', "1,234,567個"),
    (0.85, '0%', "85%"),
    (35, '0"mm"', "35mm"),
])
def test_format_rounding_matches_excel(raw, fmt, want):
    assert core.format_number(raw, fmt) == want


def test_format_rounding_reaches_extraction(tmp_path):
    def build(wb):
        ws = wb.active
        ws["A1"] = "外径"
        ws.cell(row=1, column=2, value=10.25).number_format = '0.0"mm"'
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["ZZZ", 1]]
        rules = [
          [ { mark = "外径", at = [0, 1], name = "od", mode = "format" } ],
          [],
        ]
        ''', build)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert res.rows[0][1] == "10.3mm"


def test_format_number_keeps_big_integers_and_non_numbers():
    assert core.format_number(9007199254740993, '#,##0"個"') \
        == "9,007,199,254,740,993個"
    assert core.format_number("abc", '0.0"mm"') == "abcmm"
    assert core.format_number(float("inf"), '0.0"mm"') == "infmm"


# ---------------------------------------------------------------------------
# リテラル付きでも、解釈できない数値書式は再現しない
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("raw, fmt", [
    (0.5, '# ?/?"インチ"'),            # 分数: 以前は「0インチ」
    (12345.678, '0.00E+00"N"'),       # 指数: 以前は「12345.6780N」
    (1234.5, '[>1000]0.0,"k";0"x"'),  # 条件付き
])
def test_literal_with_uninterpretable_number_stays_raw(raw, fmt):
    assert core.should_apply_format(fmt) is False
    assert core.format_number(raw, fmt) == core.to_text(raw)


@pytest.mark.parametrize("raw, fmt, want", [
    (35, '[Red]0"mm"', "35mm"),          # 色指定は値を変えない
    (35.5, '0.0"mm"_ ', "35.5mm"),       # 配置指定も値を変えない
    (590, '0"±"\\1', "590±1"),
    (26.5, '"φ1.0"\\×0.0', "φ1.0×26.5"),
])
def test_harmless_decorations_still_applied(raw, fmt, want):
    assert core.format_number(raw, fmt) == want


@pytest.mark.parametrize("raw, fmt, want", [
    (1234567, '#,##0,"千円"', "1,235千円"),   # 以前は 1,234,567千円
    (1234567, '0,', "1235"),
    (1234567, '#,##0', "1,234,567"),
    (12345678, '0.0,,"百万"', "12.3百万"),
    (1500, '#,##0.0,', "1.5"),
])
def test_thousands_scaling_comma(raw, fmt, want):
    assert core.format_number(float(raw), fmt) == want


# ---------------------------------------------------------------------------
# 設定側の見出し・除外語にも、セル値と同じ正規化をかける
# ---------------------------------------------------------------------------

def _rows(res):
    return dict(zip(core._csv_header(res.header_rows), res.rows[0]))


def test_fullwidth_section_header_in_toml_matches(tmp_path):
    """設定に全角でシートどおりに書いた見出しが、一致しなかった。"""
    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A3"] = "１．部品"
        ws["A4"] = "幅"; ws["B4"] = 5
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["１．部品", 1]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
        ]
        ''', build)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert _rows(res)["w"] == "5"
    assert not res.ngs


@pytest.mark.parametrize("cell", ["1.部品 ", " 1.部品", "1.部品　"])
def test_section_header_ignores_surrounding_spaces(tmp_path, cell):
    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A3"] = cell
        ws["A4"] = "幅"; ws["B4"] = 5
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
        ]
        ''', build)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert _rows(res)["w"] == "5"
    assert not res.ngs                    # 見出しセル自身も UNUSED にならない


def test_ignore_words_are_normalized(tmp_path):
    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A2"] = "備考（参考）"          # 全角括弧。セルは半角に正規化される
        ws["A3"] = "1.部品"
        ws["A4"] = "幅"; ws["B4"] = 5
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        ignore_words = [["備考（参考）"], []]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
        ]
        ''', build)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert [n for n in res.ngs if n.ng_type == "UNUSED"] == []


def test_conflicting_headers_after_normalization_is_error(tmp_path):
    _xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1], ["１．部品", 2]]
        rules = [ [], [], [] ]
        ''', _simple_book)
    with pytest.raises(core.ProfileError, match="正規化後"):
        core.load_profile(toml, "P")


def test_empty_section_headers_is_profile_error(tmp_path):
    """以前は max() の素の ValueError で落ちていた。"""
    _xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = []
        rules = [ [ { mark = "品番", at = [0, 1], name = "pn" } ] ]
        ''', _simple_book)
    with pytest.raises(core.ProfileError, match="section_headers"):
        core.load_profile(toml, "P")


# ---------------------------------------------------------------------------
# _ng.csv の読み戻しで "#" 始まりのシート名が消えないこと
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("with_stamp", [True, False])
def test_ng_csv_roundtrip_keeps_hash_sheet_names(tmp_path, with_stamp):
    ngs = [core.NgRecord("#001", "0.概要", "pn", "NG1", "品番", True),
           core.NgRecord("# chozu: x", "0.概要", "", "UNUSED", "余り", False),
           core.NgRecord("S2", "1.部品", "w", "NG12", "幅", False)]
    toml = tmp_path / "c.toml"
    toml.write_text("[ini]\nschema_version = 4\n", encoding="utf-8")
    stamp = core.ConfigStamp.of(toml) if with_stamp else None
    path = tmp_path / "ng.csv"
    core.save_ng_csv(path, ngs, stamp=stamp)
    back = core.load_ng_csv(path)
    assert [(n.sheet, n.ng_type) for n in back] \
        == [(n.sheet, n.ng_type) for n in ngs]


# ---------------------------------------------------------------------------
# scan_missing_sections: 救済されたセクションが隣の値を取らないこと
# ---------------------------------------------------------------------------

_RESCUE_TOML = '''
    [ini]
    schema_version = 4
    [P]
    scan_missing_sections = true
    section_headers = [["1.部品", 1], ["2.検査", 2]]
    rules = [
      [ { mark = "品番", at = [0, 1], name = "pn" } ],
      [ { mark = "幅", at = [0, 1], name = "w" } ],
      [ { mark = "試験時間", at = [0, 1], name = "t" },
        { mark = "幅", at = [0, 1], name = "w2" } ],
    ]
    '''


def _rescue_book(wb):
    ws = wb.active
    ws["A1"] = "品番"; ws["B1"] = "X1"
    ws["A3"] = "1.部品"
    ws["A4"] = "幅"; ws["B4"] = 5
    ws["A6"] = "2.検査(改)"            # 表記ゆれで見出しが取れない
    ws["A7"] = "試験時間"; ws["B7"] = 30
    ws["A8"] = "幅"; ws["B8"] = 99     # セクション2の「幅」


def test_rescued_section_does_not_take_neighbours_cells(tmp_path):
    """以前は w2 が隣のセクションの 5 を取っていた(正しくは 99)。"""
    xlsx, toml = _write(tmp_path, _RESCUE_TOML, _rescue_book)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    got = _rows(res)
    assert (got["w"], got["t"], got["w2"]) == ("5", "30", "99")


def test_rescued_section_unused_is_reported_once(tmp_path):
    """以前は同じ余りセルが両方のセクションで報告され、救済側が使った
    セルまで元のセクションの余りに出ていた。"""
    xlsx, toml = _write(tmp_path, _RESCUE_TOML, _rescue_book)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    unused = [(n.section, n.pattern) for n in res.ngs if n.ng_type == "UNUSED"]
    assert unused == [("1.部品", "2.検査(改)")]


def test_rescued_section_trace_matches_extract(tmp_path):
    """プレビュー(トレース)と抽出が同じ結果になること。"""
    from chozu import preview, trace_json
    xlsx, toml = _write(tmp_path, _RESCUE_TOML, _rescue_book)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    prof = core.load_profile(toml, "P")
    reader = core.WorkbookReader(xlsx, need_formats=prof.uses_format_mode,
                                 normalizer=prof.normalizer)
    trace = core.SheetTrace()
    row, _ngs, _stat = core.extract_sheet(
        "Sheet", reader.sheet_index("Sheet"), prof, core.ExtractOptions(),
        trace=trace)
    assert row == res.rows[0]
    assert [t.rule.name for t in trace.rule_traces] == ["pn", "w", "t", "w2"]
    rec = trace_json.sheet_to_dict(trace, prof)
    assert [(s["detected"], s["rescued"]) for s in rec["sections"]] \
        == [(True, False), (True, False), (False, True)]
    w2 = next(r for r in rec["rules"] if r["name"] == "w2")
    assert w2["chosen"]["a1"] == "A8" and w2["candidate_count"] == 1
    assert rec["unused"] == [{"section": 1, "row": 6, "col": 1, "a1": "A6",
                              "text": "2.検査(改)", "shape": "text"}]


def test_no_rescue_keeps_per_section_behaviour(tmp_path):
    """救済が無いシートでは、結果が従来と変わらないこと。"""
    toml_text = _RESCUE_TOML.replace("scan_missing_sections = true",
                                     "scan_missing_sections = false")
    xlsx, toml = _write(tmp_path, toml_text, _rescue_book)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    got = _rows(res)
    assert (got["w"], got["t"], got["w2"]) == ("5", "NG1", "NG1")
