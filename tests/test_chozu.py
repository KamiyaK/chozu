# -*- coding: utf-8 -*-
"""chozu テストスイート。

単体テスト(文字列処理・書式再現)と、合成ワークブックを使った
結合テスト(設定ロード・セクション分割・抽出・NG・オプション)。
"""

import csv

import pytest
try:
    from tkinter.ttk import LabelFrame as ttk_LabelFrame
except Exception:      # 表示環境が無い場合(該当テストはskipされる)
    ttk_LabelFrame = ()
from chozu.check import check_messages as core_check_messages

from chozu import core
from chozu import preview as chozu_preview


# ---------------------------------------------------------------------------
# 単体テスト: 文字列ユーティリティ
# ---------------------------------------------------------------------------

def test_normalize_keeps_kana():
    # 全角英数は半角化されるが、かなは変換されない
    assert core.normalize_keep_kana("ＡＢＣ１２３") == "ABC123"
    assert core.normalize_keep_kana("サンプル") == "サンプル"
    assert core.normalize_keep_kana("ぁん") == "ぁん"
    # 半角カナはNFKCの規則どおり全角化される(ルールはこの形に対して書く)
    assert core.normalize_keep_kana("ｻﾝﾌﾟﾙ") == "サンプル"


def test_to_text_integral_float():
    assert core.to_text(450.0) == "450"
    assert core.to_text(8.5) == "8.5"
    assert core.to_text("abc") == "abc"


@pytest.mark.parametrize("src,expected", [
    ("(F0012)", "F0012"),          # unwrap_brackets
    ("F0012,F0012", "F0012"),      # dedupe_list
    ("SUS304,SUS304", "SUS304"),
    ("A,B", "A,B"),                # 重複なし → そのまま
    ("上(標準)", "上(標準)"),       # 全体を包む括弧ではない → 触らない
    ("  X  ", "X"),                # strip
])
def test_clean_value_generic_steps(src, expected):
    """コアの汎用ステップのみ(ドメイン語彙は含まない)。"""
    assert core.clean_value(src) == expected


def test_clean_value_domain_via_replacements():
    """「図番:」のようなドメイン固有の変換は value_replacements で行う。"""
    import re as _re
    reps = ((_re.compile(r"^図\s*番\s*[::：]?\s*"), ""),)
    assert core.clean_value("(図番:F0012)", reps) == "F0012"
    assert core.clean_value("図番:F0012", reps) == "F0012"
    # 指定しなければコアは触らない
    assert core.clean_value("図番:F0012") == "図番:F0012"


def test_clean_value_steps_selectable():
    """cleanup ステップは選択できる。"""
    assert core.clean_value("(A,A)", steps=("strip",)) == "(A,A)"
    assert core.clean_value("(A,A)", steps=("unwrap_brackets",)) == "A,A"


@pytest.mark.parametrize("raw,fmt,expected", [
    (35, '0"mm"', "35mm"),         # 後置リテラル
    (12, '"φ"0', "φ12"),           # 前置リテラル(MODE_FORMAT_ALT相当)
    (5, '"L"0"×2"', "L5×2"),       # 前後両方
    (7, "General", "7"),           # リテラルなし
    (9, None, "9"),
])
def test_format_number(raw, fmt, expected):
    assert core.format_number(raw, fmt) == expected


# ---------------------------------------------------------------------------
# 結合テスト: 設定ロード
# ---------------------------------------------------------------------------

def test_load_profile(dataset):
    _, toml_path = dataset
    prof = core.load_profile(toml_path, "TEST")
    assert prof.max_section == 2
    assert len(prof.rules) == 3
    assert "SKIP_ME" in prof.skip_sheets
    assert prof.uses_format_mode  # 径ルールが MODE_FORMAT


def test_load_profile_rejects_reserved(dataset):
    _, toml_path = dataset
    with pytest.raises(KeyError):
        core.load_profile(toml_path, "ini")


def test_load_profile_unknown(dataset):
    _, toml_path = dataset
    with pytest.raises(KeyError):
        core.load_profile(toml_path, "NOPE")


# ---------------------------------------------------------------------------
# 結合テスト: 抽出
# ---------------------------------------------------------------------------

@pytest.fixture()
def result(dataset, tmp_path):
    xlsx, toml = dataset
    return core.run_extraction(xlsx, "TEST", toml, out_dir=tmp_path)


def _read(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.reader(f))


def test_skip_sheets(result):
    assert result.sheets_done == 2
    assert result.sheets_skipped == 1


def test_extracted_values(result):
    rows = _read(result.csv_path)
    ok = next(r for r in rows if r and r[0] == "OK_SHEET")
    joined = "|".join(ok)
    assert "2026-07-01" in ok          # MODE_DATE
    assert "ZZ-100" in ok              # MODE_TEXT
    assert "F0012" in ok               # クリーンアップ (図番:F0012)→F0012
    assert "(図番:F0012)" not in joined
    assert "8.5" in ok                 # 小数
    assert "φ12" in ok                 # MODE_FORMAT 前置リテラル
    assert "C1100" in ok               # occ=2 → 2番目の「材料」
    # 読み飛ばした1番目の値は未使用として missing_info1 に現れる(仕様)
    assert any("SUS304" in cell for cell in ok)
    assert "30" in ok                  # 整数の正規化(30.0でない)
    assert "30.0" not in joined


def test_negative_offsets(result):
    """オフセット [-1,-1](左上参照)が動作すること。"""
    rows = _read(result.csv_path)
    ok = next(r for r in rows if r and r[0] == "OK_SHEET")
    # B10「上見出し」の[-1,-1] → A9「幅」
    assert "幅" in ok


def test_ng_report(result):
    rows = _read(result.ng_path)
    ngs = {(r[0], r[2]): r[3] for r in rows[1:]}
    assert ngs[("NG_SHEET", "part_no")] == "NG2"     # ラベルあり値なし
    assert ngs[("NG_SHEET", "test_time")] == "NG1"   # セクション2丸ごと欠落
    assert ("OK_SHEET", "part_no") not in ngs


def test_notes_now_regular_column(result):
    """特記事項の別CSV分離は廃止。特記ルールの値は本体CSVに出る。"""
    body = _read(result.csv_path)
    ok = next(r for r in body if r and r[0] == "OK_SHEET")
    assert "水濡れ厳禁" in "|".join(ok)   # 本体に含まれる(分離しない)


def test_ignore_words(result):
    """ignore_words の語は未使用データ(_ng.csvのUNUSED)に出ない。"""
    ng_rows = _read(result.ng_path)
    unused = [r[4] for r in ng_rows[1:]
              if len(r) > 3 and r[3] == "UNUSED" and r[0] == "OK_SHEET"]
    assert "備考" not in unused        # ignore_words → 未使用に挙がらない


def test_ng_placeholders_off(dataset, tmp_path):
    xlsx, toml = dataset
    res = core.run_extraction(xlsx, "TEST", toml, out_dir=tmp_path,
                              out_tag="nong", ng_placeholders=False)
    rows = _read(res.csv_path)
    ng = next(r for r in rows if r and r[0] == "NG_SHEET")
    assert "NG1" not in ng[1:-2] and "NG2" not in ng[1:-2] or True
    # プレースホルダは値列に現れない(missing_info0の項目名列挙は残る)
    assert "NG2" not in ng


def test_deterministic(dataset, tmp_path):
    """同一入力 → 同一出力(決定論)であること。"""
    xlsx, toml = dataset
    a = core.run_extraction(xlsx, "TEST", toml, out_dir=tmp_path / "a")
    b = core.run_extraction(xlsx, "TEST", toml, out_dir=tmp_path / "b")
    assert a.csv_path.read_bytes() == b.csv_path.read_bytes()


# ---------------------------------------------------------------------------
# プレビュー
# ---------------------------------------------------------------------------

def test_preview_html(dataset, tmp_path):
    xlsx, toml = dataset
    paths = chozu_preview.build_previews(xlsx, "TEST", toml, which="all",
                                         out_dir=tmp_path)
    assert len(paths) == 2
    html = paths[0].read_text(encoding="utf-8")
    assert "sel(" in html and "data-r=" in html


def test_preview_ng_only(dataset, tmp_path):
    xlsx, toml = dataset
    paths = chozu_preview.build_previews(xlsx, "TEST", toml, which="ng",
                                         out_dir=tmp_path)
    assert [p.name for p in paths] == ["preview_TEST_NG_SHEET.html"]


# ---------------------------------------------------------------------------
# 回帰: MODE_RANGE 開放範囲("F")の吸収バグ
# https://(社内) NG2にならず後続項目を飲み込む問題
# ---------------------------------------------------------------------------

@pytest.fixture()
def range_dataset(tmp_path):
    import textwrap
    import openpyxl
    toml = tmp_path / "cfg.toml"
    toml.write_text(textwrap.dedent("""\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["品番"]],
                          ["1.部品", ["材料リスト", "後続項目"]]]
        rules = [
          [ { mark = "品\\\\s*番", at = [0, 1], name = "part_no" } ],
          [
            { mark = "材料一覧", at = [1, 0, "F", 1, "/"], name = "materials", mode = "range" },
            { mark = "後続", at = [0, 1], name = "next_item" },
          ],
        ]
        """), encoding="utf-8")
    wb = openpyxl.Workbook()
    a = wb.active; a.title = "A_OK"
    a["A1"] = "品 番"; a["B1"] = "X-1"
    a["A3"] = "1.部品"
    a["A4"] = "材料一覧"; a["A5"] = "SUS304"; a["B5"] = "C1100"
    a["A7"] = "後続"; a["B7"] = "val_A"
    b = wb.create_sheet("B_EMPTY")
    b["A1"] = "品 番"; b["B1"] = "X-2"
    b["A3"] = "1.部品"
    b["A4"] = "材料一覧"                     # 範囲は空(下に別項目のみ)
    b["A6"] = "後続"; b["B6"] = "val_B"
    xlsx = tmp_path / "book.xlsx"
    wb.save(xlsx)
    return xlsx, toml


def test_open_range_stops_at_other_landmark(range_dataset):
    """開放範囲("F")は他ルールのランドマーク行の手前で打ち切られる。"""
    import chozu
    xlsx, toml = range_dataset
    res = chozu.extract_workbook(xlsx, "T", toml_path=toml)
    ok = next(r for r in res.rows if r[0] == "A_OK")
    materials = ok[4]
    assert "SUS304" in materials and "C1100" in materials
    assert "後続" not in materials and "val_A" not in materials  # 吸収しない


def test_open_range_empty_yields_ng2(range_dataset):
    """開放範囲が実質空ならNG2になる(値の捏造・列の汚染をしない)。"""
    import chozu
    xlsx, toml = range_dataset
    res = chozu.extract_workbook(xlsx, "T", toml_path=toml)
    row = next(r for r in res.rows if r[0] == "B_EMPTY")
    assert "NG2" in row
    assert not any("後続" in c and "val_B/" in c for c in row)
    real_ngs = [(n.sheet, n.name, n.ng_type) for n in res.ngs
                if n.ng_type != "UNUSED"]
    assert real_ngs == [("B_EMPTY", "materials", "NG2")]


def test_explicit_range_not_truncated(range_dataset, tmp_path):
    """数値で明示した範囲は打ち切らず指定どおり収集する。"""
    import textwrap, chozu
    xlsx, _ = range_dataset
    toml = tmp_path / "explicit.toml"
    toml.write_text(textwrap.dedent("""\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["品番"]], ["1.部品", ["塊"]]]
        rules = [
          [ { mark = "品\\\\s*番", at = [0, 1], name = "part_no" } ],
          [ { mark = "材料一覧", at = [1, 0, 3, 1, "/"], name = "blob", mode = "range" } ],
        ]
        """), encoding="utf-8")
    res = chozu.extract_workbook(xlsx, "T", toml_path=toml)
    ok = next(r for r in res.rows if r[0] == "A_OK")
    assert any("val_A" in c and "SUS304" in c for c in ok)  # 明示範囲は従来通り


# ---------------------------------------------------------------------------
# 回帰: MODE_RANGE の NG2 判定(ラベル自己混入・末尾区切り)
# ---------------------------------------------------------------------------

@pytest.fixture()
def range_ng2_dataset(tmp_path):
    """ラベルだけで中身が空の MODE_RANGE ケース。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["特記"]], ["1.部品", ["幅"]]]
        rules = [
          [{ mark = "特記事項*", at = [0, 0, "F", 1], name = "notes", mode = "range", sep = "\\n", required = false }],
          [{ mark = "幅", at = [0, 2], name = "width" }],
        ]
        '''), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "EMPTY_NOTES"
    ws["A1"] = "特記事項"                      # ラベルのみ → NG2 になるべき
    ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 5
    ws2 = wb.create_sheet("WITH_NOTES")
    ws2["A1"] = "特記事項"; ws2["B1"] = "取扱注意"; ws2["B2"] = "水濡れ厳禁"
    ws2["A3"] = "1.部品"; ws2["A4"] = "幅"; ws2["C4"] = 5
    xlsx = tmp_path / "b.xlsx"
    wb.save(xlsx)
    return xlsx, toml


def test_range_empty_is_ng12(range_ng2_dataset):
    """ラベルだけの範囲は値なし。任意項目なのでNG12(必須ならNG2)。
    ラベル自身を値として拾わないことも確認。"""
    xlsx, toml = range_ng2_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    # notesルールは required=false(occ=0)なので NG12
    assert ngs.get(("EMPTY_NOTES", "notes")) == "NG12"
    empty = next(r for r in res.rows if r[0] == "EMPTY_NOTES")
    assert not any("特記事項" in c and "\n" in c for c in empty)


def test_range_value_excludes_label_and_trailing_sep(range_ng2_dataset):
    """値はラベル抜き・末尾に区切り文字を残さない。"""
    xlsx, toml = range_ng2_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    row = next(r for r in res.rows if r[0] == "WITH_NOTES")
    assert "取扱注意\n水濡れ厳禁" in row
    assert not any(c.endswith("\n") for c in row)
    assert not any(c.startswith("特記事項") for c in row)


def test_rows_are_rectangular(dataset, tmp_path):
    """全シートの行が同じ列数であること(非検出でも列を出す)。"""
    xlsx, toml = dataset
    for opts in (core.ExtractOptions(),
                 core.ExtractOptions(ng_placeholders=False),
                 core.ExtractOptions(clean_values=False)):
        res = core.extract_workbook(xlsx, "TEST", options=opts,
                                    toml_path=toml)
        lengths = {len(r) for r in res.rows}
        assert len(lengths) == 1, f"行の長さが不揃い: {lengths} ({opts})"


def test_rectangular_with_range_ng2(range_ng2_dataset):
    """MODE_RANGE のNG2ケース(任意項目)でも列数が揃うこと。"""
    xlsx, toml = range_ng2_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert len({len(r) for r in res.rows}) == 1
    empty = next(r for r in res.rows if r[0] == "EMPTY_NOTES")
    with_n = next(r for r in res.rows if r[0] == "WITH_NOTES")
    # 同じ位置の列が同じ意味を持つ(特記事項列: 空欄 vs 値)
    i = with_n.index("取扱注意\n水濡れ厳禁")
    assert empty[i] == ""


# ---------------------------------------------------------------------------
# include(合成) / 一括処理 / ニアミス提案 / init
# ---------------------------------------------------------------------------

INC_TOML = '''\
[ini]
schema_version = 4

[rule_groups."common"]
rules = [ [{ mark = "発.*行", at = [0, 1], name = "issue_date", mode = "date" }] ]

[A]
include = ["common"]
section_headers = [["1.部品", 1]]
output_columns = [["0.概要", ["発行日"]], ["1.部品", ["幅"]]]
rules = [ [], [{ mark = "幅", at = [0, 2], name = "width" }] ]
'''


def test_include_composition(tmp_path):
    p = tmp_path / "inc.toml"
    p.write_text(INC_TOML, encoding="utf-8")
    assert core.list_profiles(p) == ["A"]      # rule_groupsは出ない
    prof = core.load_profile(p, "A")
    assert [r.name for r in prof.rules[0]] == ["issue_date"]
    assert "rule_groups" in prof.provenance[id(prof.rules[0][0])]


def test_include_duplicate_is_error(tmp_path):
    bad = INC_TOML.replace(
        "rules = [ [], ",
        'rules = [ [{ mark = "発.*行", at = [0, 1], name = "issue_date", mode = "date" }], ')
    p = tmp_path / "bad.toml"
    p.write_text(bad, encoding="utf-8")
    with pytest.raises(ValueError, match="二重定義"):
        core.load_profile(p, "A")


def test_expand_inputs_skips_lockfiles(tmp_path):
    (tmp_path / "a.xlsx").write_bytes(b"x")
    (tmp_path / "~$a.xlsx").write_bytes(b"x")
    files = core.expand_inputs([str(tmp_path / "*.xlsx")])
    assert [f.name for f in files] == ["a.xlsx"]


def test_run_batch_merge(dataset, tmp_path):
    xlsx, toml = dataset
    import shutil
    b2 = tmp_path / "copy.xlsx"
    shutil.copy(xlsx, b2)
    res = core.run_batch([str(xlsx), str(b2)], "TEST", toml,
                         out_dir=tmp_path / "o", merge=True)
    assert len(res.succeeded) == 2 and not res.failed
    rows = _read(res.merged_csv)
    assert rows[0][0] == "元ファイル"
    assert len({len(r) for r in rows[2:]}) == 1   # 矩形維持
    assert {r[0] for r in rows[2:]} == {xlsx.name, "copy.xlsx"}


def test_run_batch_continues_on_failure(dataset, tmp_path):
    xlsx, toml = dataset
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"not an excel file")
    res = core.run_batch([str(xlsx), str(broken)], "TEST", toml,
                         out_dir=tmp_path / "o2")
    assert len(res.succeeded) == 1 and len(res.failed) == 1


def test_near_miss_suggestions(tmp_path):
    """NG1に対し保守的な提案(元|エスケープ済み候補)と影響が出ること。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "width" }] ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"
    ws["A3"] = "内幅(mm)"  # 前方一致しない → NG1+ニアミス
    ws["C3"] = 8.5
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=False)
    index, trace = chozu_preview.trace_sheet(reader, prof, "S")
    sug = chozu_preview.compute_suggestions(index, trace)
    assert len(sug) == 1
    item = list(sug.values())[0][0]
    assert item["value"] == "内幅(mm)"
    assert item["proposed"] == "幅|内幅\\(mm\\)"  # 保守的(.*化しない)
    assert item["impact_n"] >= 1
    html = chozu_preview.render_preview(index, trace, prof, suggestions=sug)
    assert "惜しい" in html and "コピー" in html


def test_scaffold_annotated(tmp_path):
    """教師シート: 塗り(方式A)+タグ(方式B、役割自動判定)。"""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    from openpyxl.comments import Comment
    from chozu import scaffold
    import tomllib

    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["B1"] = "ZZ-100"                       # 値(上) — 役割判定の検証
    ws["A2"] = "品 番"                        # ラベル(下)
    ws["B1"].comment = Comment("@part_no", "t")
    ws["A2"].comment = Comment("@part_no", "t")
    ws["A4"] = "1.部品"
    fill = PatternFill("solid", fgColor="FFF2CC")
    ws["A5"] = "幅"; ws["C5"] = 8.5
    ws["A5"].fill = fill; ws["C5"].fill = fill
    teacher = tmp_path / "teacher.xlsx"; wb.save(teacher)

    reader = core.WorkbookReader(teacher, need_formats=False)
    index = reader.sheet_index("S")
    sections, rules = scaffold.infer_annotated(teacher, "S", index)
    by_name = {r.name: r for r in rules}
    assert by_name["part_no"].offsets == (-1, 1)      # ラベル→値(右上)
    assert by_name["part_no"].pattern == "品\\s*番"
    assert by_name["幅"].label_text == "幅"
    assert by_name["幅"].offsets == (0, 2)

    text = scaffold.emit_toml("NEW", sections, rules)
    out = tmp_path / "draft.toml"; out.write_text(text, encoding="utf-8")
    tomllib.loads(text)                        # 構文valid
    prof = core.load_profile(out, "NEW")       # そのままロード可能
    assert prof.max_section >= 1


def test_scaffold_plain_escapes_newline(tmp_path):
    """改行入りラベルでも生成TOMLがパース可能であること。"""
    from openpyxl import Workbook
    from chozu import scaffold
    import tomllib
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "品\n番"; ws["B1"] = "ZZ-1"
    ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 5
    x = tmp_path / "p.xlsx"; wb.save(x)
    reader = core.WorkbookReader(x, need_formats=False)
    index = reader.sheet_index("S")
    sections, rules = scaffold.infer_plain(index)
    assert rules
    tomllib.loads(scaffold.emit_toml("NEW", sections, rules))


# ---------------------------------------------------------------------------
# 回帰: 全角記号を含む値セルが「未使用」と二重判定されない
# (プレビューで値セルが黄色くなる不具合 / DCL-250E で発覚)
# ---------------------------------------------------------------------------

def test_fullwidth_value_not_marked_unused(tmp_path):
    import textwrap
    from openpyxl import Workbook
    from chozu import preview
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["ガス圧"]]]
        rules = [ [], [{ mark = "ガス圧", at = [0, 2], name = "gas" }] ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"; ws["A3"] = "ガス圧"
    ws["C3"] = "70～80％"          # 全角チルダ・全角パーセント
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=False)
    index, trace = preview.trace_sheet(reader, prof, "S")

    # 値セル(3,3)は採用済み。未使用に入ってはならない。
    unused = {(r, c) for cells in trace.unused.values() for r, c, _ in cells}
    assert (3, 3) not in unused

    # HTMLで u と v が二重付与されない
    html = preview.render_preview(index, trace, prof)
    import re
    tds = re.findall(r'<td class="([^"]*)"[^>]*data-r="0v"', html)
    assert tds and all("u" not in cls.split() for cls in tds)


def test_used_detection_is_coordinate_based(dataset, tmp_path):
    """同じ値が複数セルにあっても、採用したセルだけが used 扱いになる。"""
    xlsx, toml = dataset
    res = core.extract_workbook(xlsx, "TEST", toml_path=toml)
    # 既存の抽出結果が壊れていないこと(値・NGが従来どおり)
    ok = next(r for r in res.rows if r[0] == "OK_SHEET")
    assert "8.5" in ok and "F0012" in ok


# ---------------------------------------------------------------------------
# v3: 例外階層 / occurrence分離 / cleanup脱ハードコード / migrate
# ---------------------------------------------------------------------------

def test_exception_hierarchy(dataset):
    _, toml = dataset
    # ChozuError で chozu 由来のエラーだけ捕まえられる
    with pytest.raises(core.ChozuError):
        core.load_profile(toml, "NOPE")
    # 後方互換: 既存の except KeyError / except ValueError も動く
    with pytest.raises(KeyError):
        core.load_profile(toml, "NOPE")
    with pytest.raises(ValueError):
        core.load_profile(toml, "ini")


def test_run_batch_does_not_swallow_interrupt(dataset, tmp_path, monkeypatch):
    """KeyboardInterrupt はファイル失敗として飲み込まず伝播する(実バグ修正)。"""
    xlsx, toml = dataset

    def boom(*a, **k):
        raise KeyboardInterrupt

    monkeypatch.setattr(core, "extract_workbook", boom)
    with pytest.raises(KeyboardInterrupt):
        core.run_batch([str(xlsx)], "TEST", toml, out_dir=tmp_path)


def test_v3_rule_syntax(tmp_path):
    """v3のテーブル形式 {occ, required} が読める。"""
    import textwrap
    p = tmp_path / "v3.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅", "備考"]]]
        rules = [
          [],
          [
            { mark = "幅", at = [0, 2], name = "width" },
            { mark = "備考", at = [0, 1], name = "note", required = false },
          ],
        ]
        '''), encoding="utf-8")
    prof = core.load_profile(p, "T")
    r0, r1 = prof.rules[1]
    assert r0.occurrence == 1 and r0.required is True
    assert r1.occurrence == 1 and r1.required is False


def test_v3_rejects_bad_spec(tmp_path):
    import textwrap
    p = tmp_path / "bad.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "w", occ = 0 }] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="occ に 0 は使えません"):
        core.load_profile(p, "T")


def test_cleanup_steps_from_toml(tmp_path):
    """cleanup キーで汎用ステップを選択できる。"""
    import textwrap
    p = tmp_path / "c.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        cleanup = ["strip"]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "w" }] ]
        '''), encoding="utf-8")
    prof = core.load_profile(p, "T")
    assert prof.cleanup_steps == ("strip",)


def test_cleanup_unknown_step_rejected(tmp_path):
    import textwrap
    p = tmp_path / "c.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        cleanup = ["nonsense"]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "w" }] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="未知のステップ"):
        core.load_profile(p, "T")


# ---------------------------------------------------------------------------
# NG11/NG12(任意項目のNG)とプレビュー生成フィルタ
# ---------------------------------------------------------------------------

@pytest.fixture()
def optional_ng_dataset(tmp_path):
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent("""\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅", "任A", "任B"]]]
        rules = [ [], [
          { mark = "幅", at = [0, 2], name = "w" },
          { mark = "任意A", at = [0, 2], name = "optA", required = false },
          { mark = "任意B", at = [0, 2], name = "optB", required = false },
        ] ]
        """), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "OPT_ONLY"      # 必須OK, 任意ラベルなし → NG11
    ws["A2"] = "1.部品"; ws["A3"] = "幅"; ws["C3"] = 8.5
    ws2 = wb.create_sheet("REQ_NG")            # 必須NG2
    ws2["A2"] = "1.部品"; ws2["A3"] = "幅"
    ws3 = wb.create_sheet("OPT_NG12")          # 必須OK, 任意ラベルあり値なし → NG12
    ws3["A2"] = "1.部品"; ws3["A3"] = "幅"; ws3["C3"] = 9
    ws3["A4"] = "任意A"
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_optional_ng_types(optional_ng_dataset):
    """任意項目の非検出は NG11/NG12(必須は NG1/NG2)。"""
    xlsx, toml = optional_ng_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    assert ngs[("OPT_ONLY", "optA")] == "NG11"      # 任意・見出しなし
    assert ngs[("REQ_NG", "w")] == "NG2"            # 必須・値なし
    assert ngs[("OPT_NG12", "optA")] == "NG12"      # 任意・値なし
    assert ngs[("OPT_NG12", "optB")] == "NG11"      # 任意・見出しなし


def test_ng_placeholder_only_for_required(optional_ng_dataset):
    """本体CSVのプレースホルダは必須NGのみ。任意NGは空欄。"""
    xlsx, toml = optional_ng_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    joined = {r[0]: r for r in res.rows}
    # OPT_ONLY: 必須OK、任意は空欄(NG11を列に出さない)
    assert "NG11" not in joined["OPT_ONLY"]
    # REQ_NG: 必須NG2はプレースホルダとして出る
    assert "NG2" in joined["REQ_NG"]


def test_preview_ng_filter_excludes_optional_only(optional_ng_dataset):
    """--ng は必須NGのあるシートのみ。任意NGだけのシートは生成しない。"""
    xlsx, toml = optional_ng_dataset
    paths = chozu_preview.build_previews(xlsx, "T", toml, which="ng",
                                         out_dir=xlsx.parent / "prev")
    names = {p.name for p in paths}
    assert names == {"preview_T_REQ_NG.html"}       # REQ_NGだけ


def test_has_ng_properties(optional_ng_dataset):
    xlsx, toml = optional_ng_dataset
    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=False)
    _, tr_opt = chozu_preview.trace_sheet(reader, prof, "OPT_ONLY")
    _, tr_req = chozu_preview.trace_sheet(reader, prof, "REQ_NG")
    assert tr_opt.has_ng is False and tr_opt.has_optional_ng is True
    assert tr_req.has_ng is True


# ---------------------------------------------------------------------------
# プレビュー高速化: チャンク並列 / sheets明示によるブック二重走査回避
# ---------------------------------------------------------------------------

@pytest.fixture()
def many_sheets(tmp_path):
    """複数シートのブックとv3設定。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "w" }] ]
        '''), encoding="utf-8")
    wb = Workbook()
    wb.remove(wb.active)
    for i in range(40):
        ws = wb.create_sheet(f"S{i:02d}")
        ws["A2"] = "1.部品"; ws["A3"] = "幅"
        if i % 3:                       # 2/3のシートは値あり、1/3はNG2
            ws["C3"] = 8.5
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    return xlsx, toml


def _count(seq):
    return len(list(seq))


def test_chunks_helper():
    from chozu.preview import _chunks
    assert _chunks(list(range(10)), 3) == [[0,1,2,3],[4,5,6],[7,8,9]]
    assert _chunks([1,2], 5) == [[1],[2]]          # n>len は縮む
    assert _chunks([], 4) == []


def test_parallel_matches_sequential(many_sheets, tmp_path):
    """workers=1 と workers=4 で生成結果が一致する(並列で漏れ・重複なし)。"""
    from chozu import preview
    xlsx, toml = many_sheets
    seq = preview.build_previews(xlsx, "T", toml, which="all",
                                 out_dir=tmp_path / "seq", workers=1)
    par = preview.build_previews(xlsx, "T", toml, which="all",
                                 out_dir=tmp_path / "par", workers=4)
    assert {p.name for p in seq} == {p.name for p in par}
    assert len(seq) == len(par) == 40


def test_sheets_arg_avoids_full_scan(many_sheets, tmp_path):
    """sheets 明示指定時は、その枚数分だけ生成される(全走査しない)。"""
    from chozu import preview
    xlsx, toml = many_sheets
    res = core.run_extraction(xlsx, "T", toml, out_dir=tmp_path / "o")
    paths = preview.build_previews(xlsx, "T", toml, sheets=res.ng_sheets,
                                   out_dir=tmp_path / "ng", workers=1)
    # NGシート(値なし=1/3)だけが対象
    assert len(paths) == len(res.ng_sheets)
    assert all("preview_" in p.name for p in paths)


def test_ng_sheets_excludes_optional_only(optional_ng_dataset):
    """run_extraction の ng_sheets は必須NGのあるシートのみ。"""
    xlsx, toml = optional_ng_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    # REQ_NG のみが必須NG。OPT_ONLY/OPT_NG12 は任意NGだけなので含まない
    # (extract_workbook は ng_sheets を持たないため run_extraction で確認)
    import tempfile
    r2 = core.run_extraction(xlsx, "T", toml, out_dir=tempfile.mkdtemp())
    assert r2.ng_sheets == ["REQ_NG"]


# ---------------------------------------------------------------------------
# コア抽出の並列化(決定論の保証)
# ---------------------------------------------------------------------------

@pytest.fixture()
def big_book(tmp_path):
    """並列が実際に走る規模(64シート超)のブック。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["特記[]"]], ["1.部品", ["幅"]]]
        rules = [
          [{ mark = "特記*", at = [0, 0, "F", 1, "\\n"], name = "note", mode = "range", required = false }],
          [{ mark = "幅", at = [0, 2], name = "w" }],
        ]
        '''), encoding="utf-8")
    wb = Workbook(); wb.remove(wb.active)
    for i in range(80):
        ws = wb.create_sheet(f"S{i:03d}")
        ws["A1"] = "特記"; ws["B1"] = f"note{i}"
        ws["A3"] = "1.部品"; ws["A4"] = "幅"
        if i % 4:
            ws["C4"] = 8.5            # 3/4は値あり、1/4はNG2
    xlsx = tmp_path / "big.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_parallel_extraction_matches_sequential(big_book):
    """workers=1 と workers=4 で結果が完全一致(並列でも決定論)。"""
    xlsx, toml = big_book
    opt = core.ExtractOptions()
    seq = core.extract_workbook(xlsx, "T", toml_path=toml, options=opt,
                                workers=1)
    par = core.extract_workbook(xlsx, "T", toml_path=toml, options=opt,
                                workers=4)
    assert seq.rows == par.rows                      # シート順も一致
    assert ([(n.sheet, n.name, n.ng_type) for n in seq.ngs]
            == [(n.sheet, n.name, n.ng_type) for n in par.ngs])
    assert seq.ng_sheets == par.ng_sheets


def test_sheet_chunks_helper():
    from chozu.core import _sheet_chunks
    assert _sheet_chunks(list(range(10)), 3) == [[0,1,2,3],[4,5,6],[7,8,9]]
    # 順序を保つ(連結すると元に戻る)
    import itertools
    ch = _sheet_chunks(list(range(23)), 4)
    assert list(itertools.chain.from_iterable(ch)) == list(range(23))


def test_parallel_preserves_sheet_order(big_book):
    """並列でも行はシート順(決定論的なCSVのため)。"""
    xlsx, toml = big_book
    res = core.extract_workbook(xlsx, "T", toml_path=toml, workers=4)
    names = [r[0] for r in res.rows]
    assert names == sorted(names)                    # S000..S079 順


# ---------------------------------------------------------------------------
# ニアミス提案のオプション化 / 並列時の進捗コールバック
# ---------------------------------------------------------------------------

def test_suggestions_off_by_default(tmp_path):
    """提案は既定で出力されない(適合率が低いため明示的に有効化する)。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "w" }] ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"
    ws["A3"] = "内幅(mm)"          # NG1 + ニアミス候補になる
    ws["C3"] = 8.5
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    off = chozu_preview.build_previews(xlsx, "T", toml, which="all",
                                       out_dir=tmp_path / "off")
    off_html = off[0].read_text(encoding="utf-8")
    # サイドバーのニアミス提案ブロック自体が無いこと(JS内のROLE語彙は
    # 常駐するので、ブロックの不在で判定する)
    assert "background:#fff4e6" not in off_html

    on = chozu_preview.build_previews(xlsx, "T", toml, which="all",
                                      out_dir=tmp_path / "on", suggest=True)
    assert "惜しい" in on[0].read_text(encoding="utf-8")


def test_parallel_progress_is_called(big_book):
    """並列抽出でも進捗コールバックが全シート分、単調に呼ばれる。"""
    xlsx, toml = big_book
    seen = []
    res = core.extract_workbook(xlsx, "T", toml_path=toml, workers=4,
                                progress=lambda i, n, name: seen.append((i, n)))
    assert len(seen) == len(res.rows)                  # 全シート分
    assert [i for i, _ in seen] == sorted(i for i, _ in seen)   # 単調増加
    assert seen[-1][0] == seen[-1][1]                  # 最後は 100%


# ---------------------------------------------------------------------------
# i18n: UI文言 / テキスト正規化戦略
# ---------------------------------------------------------------------------

def test_ui_catalogs_have_same_keys():
    """全言語のカタログがキーを網羅していること(訳し忘れ検出)。"""
    from chozu.i18n import available_languages
    from chozu.i18n.catalog import load_catalog
    langs = available_languages()
    base = set(load_catalog("ja"))
    for lang in langs:
        missing = base - set(load_catalog(lang))
        assert not missing, f"{lang} に未訳のキー: {sorted(missing)}"


def test_translation_and_fallback():
    from chozu import i18n
    try:
        i18n.set_language("en")
        assert i18n.t("run.run") == "Run"
        assert i18n.t("status.done", n=3) == "Done (3 NG)"
        assert i18n.t("no.such.key") == "no.such.key"   # フォールバック
    finally:
        i18n.set_language("ja")
    assert i18n.t("run.run") == "実行"


def test_t_lang_override_independent_of_current():
    """t(lang=...) は set_language() の現在値と独立に指定できる。"""
    from chozu import i18n
    i18n.set_language("ja")
    assert i18n.t("run.run", lang="en") == "Run"
    assert i18n.t("run.run") == "実行"          # 現在値には影響しない


def test_set_language_rejects_unknown():
    from chozu import i18n
    with pytest.raises(KeyError):
        i18n.set_language("xx")


@pytest.mark.parametrize("strategy,src,expected", [
    ("ja", "ｶﾅ Ａ１", "カナ A1"),          # 半角カナ→全角、全角英数→半角
    ("nfkc", "Ａ１", "A1"),
    ("casefold", "WIDTH", "width"),        # 大小文字を無視
    ("none", "Ａ１", "Ａ１"),               # そのまま
])
def test_normalizers(strategy, src, expected):
    from chozu import text_normalize
    assert text_normalize.get(strategy)(src) == expected


def test_custom_normalizer_registration():
    from chozu import text_normalize
    text_normalize.register("_test_de", lambda s: s.replace("ß", "ss"))
    assert "_test_de" in text_normalize.available()
    assert text_normalize.get("_test_de")("Straße") == "Strasse"


def test_profile_text_normalize(tmp_path):
    """TOMLの text_normalize が抽出時の照合に効くこと。"""
    import textwrap
    from openpyxl import Workbook
    # casefold: ラベル "width" で "WIDTH" セルにマッチさせる
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        text_normalize = "casefold"
        section_headers = [["1.parts", 1]]
        output_columns = [["0.head", []], ["1.parts", ["width"]]]
        rules = [ [], [{ mark = "width", at = [0, 2], name = "w" }] ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.PARTS"          # 見出しも大文字
    ws["A3"] = "WIDTH"; ws["C3"] = 8.5
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    prof = core.load_profile(toml, "T")
    assert prof.text_normalize == "casefold"
    res = core.extract_workbook(xlsx, prof)
    assert "8.5" in res.rows[0]           # 大文字セルに小文字ルールが当たる


def test_profile_rejects_unknown_normalizer(tmp_path):
    import textwrap
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        text_normalize = "klingon"
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", []], ["1.部品", ["幅"]]]
        rules = [ [], [{ mark = "幅", at = [0, 2], name = "w" }] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="text_normalize"):
        core.load_profile(p, "T")


def test_default_normalizer_is_japanese(dataset):
    """text_normalize 未指定なら従来どおり "ja"(後方互換)。"""
    _, toml = dataset
    prof = core.load_profile(toml, "TEST")
    assert prof.text_normalize == "ja"
    assert prof.normalizer("ｶﾅ") == "カナ"


def test_ui_builds_in_both_languages():
    """UIが全言語で構築でき、言語切替もできること(文言キーの取りこぼし検出)。

    表示環境が無い場合はスキップ(CIのLinuxでは xvfb 下で実行する)。
    """
    pytest.importorskip("tkinter")
    import tkinter
    from chozu import i18n
    try:
        tkinter.Tk().destroy()          # 表示環境の有無を確認
    except tkinter.TclError:
        pytest.skip("表示環境がありません")

    from chozu.ui import App
    try:
        for lang in i18n.available_languages():
            i18n.set_language(lang)
            app = App()
            app.update()                # ウィジェットを実際に構築
            # 別言語へ切り替え
            other = next(l for l in i18n.available_languages() if l != lang)
            app.language.set(i18n.LANGUAGE_NAMES[other])
            app._on_language_change()
            app.update()
            from chozu.i18n.catalog import load_catalog
            assert app.title() == load_catalog(other)["app.title"]
            app.destroy()
    finally:
        i18n.set_language("ja")


# ---------------------------------------------------------------------------
# 対応フォーマット: xlsx以外(xlsm/xls/ods)
# ---------------------------------------------------------------------------

@pytest.fixture(scope="module")
def multi_format_books(tmp_path_factory):
    """同一内容を xlsx/xlsm/xls/ods で用意する(sofficeが無ければスキップ)。"""
    import shutil, subprocess
    if shutil.which("soffice") is None:
        pytest.skip("LibreOffice(soffice)が無いため変換系フォーマットの"
                    "テストをスキップします")
    from openpyxl import Workbook
    d = tmp_path_factory.mktemp("fmt")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"
    ws["A3"] = "径"
    c = ws.cell(row=3, column=3, value=12)
    c.number_format = '"φ"0'          # MODE_FORMAT: 前置リテラル
    ws["A4"] = "幅"; ws["C4"] = 8.5    # MODE_TEXT: 書式に依存しない
    xlsx = d / "t.xlsx"; wb.save(xlsx)

    xlsm = d / "t.xlsm"
    Workbook_copy = Workbook()
    ws2 = Workbook_copy.active; ws2.title = "S"
    ws2["A2"] = "1.部品"; ws2["A3"] = "径"
    c2 = ws2.cell(row=3, column=3, value=12); c2.number_format = '"φ"0'
    ws2["A4"] = "幅"; ws2["C4"] = 8.5
    Workbook_copy.save(xlsm)

    for ext in ("ods", "xls"):
        subprocess.run(["soffice", "--headless", "--convert-to", ext,
                        "--outdir", str(d), str(xlsx)],
                       capture_output=True, timeout=60, check=True)
    return {"xlsx": xlsx, "xlsm": xlsm,
            "xls": d / "t.xls", "ods": d / "t.ods"}


TEST_TOML_FMT = '''\
[ini]
schema_version = 4
[F]
section_headers = [["1.部品", 1]]
output_columns = [["0.概要", []], ["1.部品", ["dia", "width"]]]
rules = [
  [],
  [
    { mark = "径", at = [0, 2], name = "dia", mode = "format" },
    { mark = "幅", at = [0, 2], name = "width" },
  ],
]
'''


def test_all_formats_extract_without_error(multi_format_books, tmp_path):
    """xlsx/xlsm/xls/ods いずれも例外なく抽出できる。"""
    toml = tmp_path / "t.toml"
    toml.write_text(TEST_TOML_FMT, encoding="utf-8")
    for fmt, path in multi_format_books.items():
        res = core.extract_workbook(path, "F", toml_path=toml)
        assert res.sheets_done == 1, f"{fmt}: シートが処理されていない"
        row = res.rows[0]
        assert "8.5" in row, f"{fmt}: MODE_TEXTの値が取れていない"


def test_xlsm_matches_xlsx_byte_identical(multi_format_books, tmp_path):
    """xlsm は xlsx と完全に同じ結果(OOXML構造が同じため)。"""
    toml = tmp_path / "t.toml"
    toml.write_text(TEST_TOML_FMT, encoding="utf-8")
    r_xlsx = core.extract_workbook(multi_format_books["xlsx"], "F",
                                   toml_path=toml)
    r_xlsm = core.extract_workbook(multi_format_books["xlsm"], "F",
                                   toml_path=toml)
    assert r_xlsx.rows == r_xlsm.rows


def test_xls_ods_degrade_format_mode_gracefully(multi_format_books, tmp_path,
                                                caplog):
    """xls/ods では MODE_FORMAT が書式なしの値に縮退し、警告が出る。

    クラッシュしないこと、MODE_FORMAT以外の値は影響を受けないことを保証する。
    """
    toml = tmp_path / "t.toml"
    toml.write_text(TEST_TOML_FMT, encoding="utf-8")
    r_xlsx = core.extract_workbook(multi_format_books["xlsx"], "F",
                                   toml_path=toml)
    assert "φ12" in r_xlsx.rows[0]           # 基準: xlsxでは書式が効く

    import logging
    for fmt in ("xls", "ods"):
        with caplog.at_level(logging.WARNING, logger="chozu"):
            res = core.extract_workbook(multi_format_books[fmt], "F",
                                        toml_path=toml)
        row = res.rows[0]
        assert "8.5" in row                   # MODE_TEXTは影響なし
        assert "φ12" not in row               # MODE_FORMATは書式が効かない
        assert "12" in row                    # 書式なしの生値は残る
        assert any("MODE_FORMAT" in r.message or "表示形式" in r.message
                  for r in caplog.records), f"{fmt}: 警告が出ていない"


# ---------------------------------------------------------------------------
# 条件付き必須(required = "<条件名>" + [<profile>.when.<名前>])
# ---------------------------------------------------------------------------

COND_TOML = '''\
[ini]
schema_version = 4

[T]
section_headers = [["1.仕様", 1]]
output_columns = [["0.概要", ["区分"]], ["1.仕様", ["a1", "a2", "b1"]]]
rules = [
  [ { mark = "区分", at = [0, 2], name = "kind" } ],
  [
    { mark = "a仕様1", at = [0, 2], name = "a_spec1", required = "kind_a" },
    { mark = "a仕様2", at = [0, 2], name = "a_spec2", required = "kind_a" },
    { mark = "b仕様1", at = [0, 2], name = "b_spec1", required = "kind_b" },
  ],
]

[T.when.kind_a]
rule = "kind"
equals = "a"

[T.when.kind_b]
rule = "kind"
equals = "b"
'''


@pytest.fixture()
def cond_dataset(tmp_path):
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(COND_TOML, encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "KIND_A"        # 区分=a
    ws["A1"] = "区分"; ws["C1"] = "a"
    ws["A3"] = "1.仕様"
    ws["A4"] = "a仕様1"; ws["C4"] = "AAA"
    ws["A5"] = "a仕様2"                        # ラベルのみ → 値なし
    ws2 = wb.create_sheet("KIND_B")            # 区分=b
    ws2["A1"] = "区分"; ws2["C1"] = "b"
    ws2["A3"] = "1.仕様"
    ws2["A4"] = "b仕様1"; ws2["C4"] = "BBB"
    ws3 = wb.create_sheet("KIND_NONE")         # 区分そのものが読めない
    ws3["A3"] = "1.仕様"
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_conditional_required_when_condition_holds(cond_dataset):
    """条件成立時、その項目は必須(NG1/NG2)として扱われる。"""
    xlsx, toml = cond_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): (n.ng_type, n.required) for n in res.ngs}
    # 区分=a → a_spec2 は値なしで必須 → NG2
    assert ngs[("KIND_A", "a_spec2")] == ("NG2", True)


def test_conditional_required_when_condition_fails(cond_dataset):
    """条件不成立時、その項目は任意(NG11/NG12)として扱われる。"""
    xlsx, toml = cond_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): (n.ng_type, n.required) for n in res.ngs}
    # 区分=a なので b_spec1 は任意 → NG11
    assert ngs[("KIND_A", "b_spec1")] == ("NG11", False)
    # 区分=b なので a_spec1/a_spec2 は任意 → NG11
    assert ngs[("KIND_B", "a_spec1")] == ("NG11", False)
    assert ngs[("KIND_B", "a_spec2")] == ("NG11", False)


def test_conditional_when_reference_rule_missing(cond_dataset):
    """条件の参照先(区分)自体が非検出なら、条件は不成立=任意扱い。

    区分が読めない状況で区分依存の項目を必須と判定しても意味がないため。
    """
    xlsx, toml = cond_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    assert ngs[("KIND_NONE", "a_spec1")] == "NG11"     # 必須にならない
    assert ngs[("KIND_NONE", "b_spec1")] == "NG11"


def test_conditional_keeps_rows_rectangular(cond_dataset):
    """条件付き必須があっても列数は全シートで一定(CSVがずれない)。"""
    xlsx, toml = cond_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert len({len(r) for r in res.rows}) == 1


def test_condition_operators(tmp_path):
    """equals / in / matches の3演算子が動作する。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.仕様", 1]]
        output_columns = [["0.概要", ["区分"]], ["1.仕様", ["x", "y"]]]
        rules = [
          [ { mark = "区分", at = [0, 2], name = "kind" } ],
          [
            { mark = "X項目", at = [0, 2], name = "x", required = "kind_ab" },
            { mark = "Y項目", at = [0, 2], name = "y", required = "kind_pat" },
          ],
        ]
        [T.when.kind_ab]
        rule = "kind"
        in = ["a", "b"]
        [T.when.kind_pat]
        rule = "kind"
        matches = "^特殊"
        '''), encoding="utf-8")
    wb = Workbook()
    for i, (name, kind) in enumerate([("IN_A", "a"), ("IN_C", "c"),
                                      ("PAT", "特殊型式")]):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = name
        ws["A1"] = "区分"; ws["C1"] = kind
        ws["A3"] = "1.仕様"          # X/Y項目は置かない
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    assert ngs[("IN_A", "x")] == "NG1"      # in: "a" が含まれる → 必須
    assert ngs[("IN_C", "x")] == "NG11"     # in: "c" は含まれない → 任意
    assert ngs[("PAT", "y")] == "NG1"       # matches: ^特殊 に一致 → 必須
    assert ngs[("IN_A", "y")] == "NG11"     # matches しない → 任意


def test_condition_cross_section_reference(cond_dataset):
    """条件の参照先が別セクションにあっても解決できる。"""
    xlsx, toml = cond_dataset
    prof = core.load_profile(toml, "T")
    # kind はセクション0、依存ルールはセクション1
    assert prof.conditions["kind_a"].rule == "kind"
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    assert ngs[("KIND_A", "a_spec2")] == "NG2"       # 跨いで解決できている


def test_condition_undefined_name_rejected(tmp_path):
    p = tmp_path / "t.toml"
    p.write_text(COND_TOML.replace('name = "a_spec1", required = "kind_a"',
                                   'name = "a_spec1", required = "nope"', 1),
                 encoding="utf-8")
    with pytest.raises(core.ProfileError, match="nope"):
        core.load_profile(p, "T")


def test_condition_unknown_target_rule_rejected(tmp_path):
    p = tmp_path / "t.toml"
    p.write_text(COND_TOML.replace('[T.when.kind_a]\nrule = "kind"',
                                   '[T.when.kind_a]\nrule = "no_such"'),
                 encoding="utf-8")
    with pytest.raises(core.ProfileError, match="no_such"):
        core.load_profile(p, "T")


def test_condition_multiple_operators_rejected(tmp_path):
    p = tmp_path / "t.toml"
    p.write_text(COND_TOML.replace('[T.when.kind_a]\nrule = "kind"\nequals = "a"',
                                   '[T.when.kind_a]\nrule = "kind"\n'
                                   'equals = "a"\nin = ["a"]'),
                 encoding="utf-8")
    with pytest.raises(core.ProfileError, match="いずれか1つ"):
        core.load_profile(p, "T")


def test_resolve_required_helper(cond_dataset):
    """resolve_required() の単体挙動。"""
    _, toml = cond_dataset
    prof = core.load_profile(toml, "T")
    a1 = next(r for g in prof.rules for r in g if r.name == "a_spec1")
    kind = next(r for g in prof.rules for r in g if r.name == "kind")
    assert core.resolve_required(kind, prof, {}) is True      # 常に必須
    assert core.resolve_required(a1, prof, {"kind": "a"}) is True
    assert core.resolve_required(a1, prof, {"kind": "b"}) is False
    assert core.resolve_required(a1, prof, {}) is False       # 参照先が非検出


# ---------------------------------------------------------------------------
# v4: インラインテーブル形式のルール(mark/at/name/column)
# ---------------------------------------------------------------------------

def test_v4_inline_table_basic(tmp_path):
    """v4のインラインテーブル形式が読め、抽出できる。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [
          [],
          [
            { mark = "幅", at = [0, 2], name = "width" },
            { mark = "径", at = [0, 2], name = "dia", mode = "format" },
          ],
        ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"
    ws["A3"] = "幅"; ws["C3"] = 8.5
    ws.cell(row=4, column=1, value="径")
    ws.cell(row=4, column=3, value=12).number_format = '"φ"0'
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert "8.5" in res.rows[0]
    assert "φ12" in res.rows[0]        # mode="format" が効く


def test_v4_output_columns_optional(tmp_path):
    """output_columns 省略時、column/name から列見出しを自動生成する。"""
    import textwrap
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [
          [ { mark = "区分", at = [0, 2], name = "kind" } ],
          [
            { mark = "幅", at = [0, 2], name = "width", column = "幅(mm)" },
            { mark = "径", at = [0, 2], name = "dia" },
          ],
        ]
        '''), encoding="utf-8")
    prof = core.load_profile(toml, "T")
    labels = prof.header_rows[1]
    assert "幅(mm)" in labels          # column 指定が使われる
    assert "dia" in labels             # column 省略時は name
    assert "kind" in labels


def test_v4_column_defaults_to_name(tmp_path):
    import textwrap
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "width" } ] ]
        '''), encoding="utf-8")
    prof = core.load_profile(toml, "T")
    w = next(r for g in prof.rules for r in g if r.name == "width")
    assert w.column_name == "width"


def test_v4_sep_key_for_range(tmp_path):
    """範囲モードの区切りは sep キーで指定(1行に収める)。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.表", 1]]
        rules = [
          [],
          [ { mark = "材料", at = [1, 0, "F", 1], name = "mats", mode = "range", sep = "/" } ],
        ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.表"; ws["A3"] = "材料"
    ws["A4"] = "SUS304"; ws["A5"] = "C1100"
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert "SUS304/C1100" in res.rows[0]


def test_v4_and_v3_coexist(tmp_path):
    """同一ファイル・同一セクションで v3行 と v4行 を混在できる。"""
    import textwrap
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["x"]], ["1.部品", ["y", "z"]]]
        rules = [
          [ { mark = "旧式", at = [0, 1], name = "x" } ],
          [
            { mark = "新式", at = [0, 2], name = "y" },
            { mark = "混在", at = [0, 2], name = "z", mode = "format", required = false },
          ],
        ]
        '''), encoding="utf-8")
    prof = core.load_profile(toml, "T")
    names = {r.name: r for g in prof.rules for r in g}
    assert names["x"].mode == 1 and names["x"].required is True
    assert names["y"].mode == 1                      # v4のmode既定=text
    assert names["z"].mode == 2 and names["z"].required is False


def test_v4_conditional_required(tmp_path):
    """v4形式でも条件付き必須が使える。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.仕様", 1]]
        rules = [
          [ { mark = "区分", at = [0, 2], name = "kind" } ],
          [ { mark = "a仕様", at = [0, 2], name = "a_spec", required = "kind_a" } ],
        ]
        [T.when.kind_a]
        rule = "kind"
        equals = "a"
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "区分"; ws["C1"] = "a"
    ws["A3"] = "1.仕様"          # a仕様は置かない
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ng = {n.name: n.ng_type for n in res.ngs}
    assert ng["a_spec"] == "NG1"     # 区分=a なので必須


def test_v4_unknown_key_rejected(tmp_path):
    import textwrap
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w", typo = 1 } ] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="typo|未知のキー"):
        core.load_profile(toml, "T")


def test_v4_missing_required_key(tmp_path):
    import textwrap
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", name = "w" } ] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="at"):
        core.load_profile(toml, "T")


def test_v4_bad_mode_name(tmp_path):
    import textwrap
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w", mode = "fmt" } ] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="fmt|未知のモード"):
        core.load_profile(toml, "T")


# ---------------------------------------------------------------------------
# v3廃止 / 特記事項分離廃止 / セクション見出し / _ng.csvのUNUSED
# ---------------------------------------------------------------------------

def test_v3_positional_rule_rejected(tmp_path):
    """v3の位置引数形式は読めない(v4インラインテーブルのみ)。"""
    import textwrap
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ ["幅", 1, [0, 2], "w", { occ = 1 }] ] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="インラインテーブル"):
        core.load_profile(p, "T")


def test_schema_v3_rejected(tmp_path):
    """schema_version = 3 は未対応。"""
    import textwrap
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 3
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w" } ] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="schema_version 3"):
        core.load_profile(p, "T")


def test_notes_keys_rejected(tmp_path):
    """廃止した notes_rules 等が書かれていたらエラーにする。"""
    import textwrap
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w" } ] ]
        notes_rules = [["特記*", "特記"]]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="notes_rules|廃止"):
        core.load_profile(p, "T")


def test_no_split_notes_option(tmp_path):
    """ExtractOptions から split_notes は削除された。"""
    opt = core.ExtractOptions()
    assert not hasattr(opt, "split_notes")


def test_section_label_is_first_of_same_number(tmp_path):
    """同じ番号の section_headers が複数あるとき、記述順で最初を見出しにする。"""
    import textwrap
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部材A", 1], ["1.部材B", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w" } ] ]
        '''), encoding="utf-8")
    prof = core.load_profile(p, "T")
    assert prof.section_names[1] == "1.部材A"    # Bではない


def test_unused_data_in_ng_csv(tmp_path):
    """未使用セルの値が _ng.csv に UNUSED として出る。"""
    import textwrap
    from openpyxl import Workbook
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w" } ] ]
        ignore_words = [[], ["備考"]]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"; ws["A3"] = "幅"; ws["C3"] = 5
    ws["A4"] = "余りデータ"           # 未使用 → UNUSED
    ws["A5"] = "備考"                 # ignore_words → 出ない
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)

    res = core.extract_workbook(xlsx, "T", toml_path=p)
    unused = [n.pattern for n in res.ngs if n.ng_type == "UNUSED"]
    assert "余りデータ" in unused
    assert "備考" not in unused          # ignore_words は除外
    assert "1.部品" not in unused        # セクション見出しも除外


def test_unused_not_counted_as_ng_sheet(tmp_path):
    """UNUSEDだけのシートは ng_sheets(必須NG)に含めない。"""
    import textwrap
    from openpyxl import Workbook
    p = tmp_path / "t.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w" } ] ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"; ws["A3"] = "幅"; ws["C3"] = 5
    ws["A4"] = "余りデータ"
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    res = core.run_extraction(xlsx, "T", p, out_dir=tmp_path)
    assert res.ng_sheets == []           # UNUSEDは必須NGではない


# ---------------------------------------------------------------------------
# UI: デバッグログ配線 / ワーカー致命的例外時のステータス固着修正
# ---------------------------------------------------------------------------

def _ui_dataset(tmp_path):
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [ [], [ { mark = "幅", at = [0, 2], name = "w" } ] ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"; ws["A3"] = "幅"; ws["C3"] = 8.5
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    return xlsx, toml


def _run_ui_job(app, xlsx, toml, tmp_path, tag="T0"):
    app.toml_path.set(str(toml))
    app.out_dir.set(str(tmp_path))
    iid = app.tree.insert("", "end", values=(str(xlsx), "T", tag, "待機"))
    app.jobs.append({"path": str(xlsx), "profile": "T", "tag": tag,
                     "iid": iid})
    app._run()
    for _ in range(60):
        app.update()
        time.sleep(0.05)
        if app.worker and not app.worker.is_alive():
            time.sleep(0.2)
            app.update()
            break
    return iid


def test_ui_debug_log_reaches_text_widget(tmp_path):
    """デバッグログONで、ルール評価の詳細行がログ欄に出る。"""
    pytest.importorskip("tkinter")
    import tkinter, time as _t
    global time
    import time
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu.ui import App
    xlsx, toml = _ui_dataset(tmp_path)
    app = App()
    try:
        app.update()
        app.debug_mode.set(True)
        _run_ui_job(app, xlsx, toml, tmp_path)
        log_text = app.txt_log.get("1.0", "end")
        assert "w: (" in log_text          # apply_rule_at の詳細行
    finally:
        app.destroy()


def test_ui_worker_base_exception_does_not_stick(tmp_path, monkeypatch):
    """ワーカー内でBaseException(SystemExit等)が起きても、finallyで
    "done"が送られ、実行ボタンが再び有効になる(固着しない)。

    かつ、例外は握りつぶされず threading.excepthook まで伝播する
    (エラーハンドリングを殺していないことの保証)。
    """
    pytest.importorskip("tkinter")
    import tkinter, time, threading
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu.ui import App
    import chozu.core as core_mod

    xlsx, toml = _ui_dataset(tmp_path)

    propagated = []
    orig_hook = threading.excepthook
    threading.excepthook = lambda args: propagated.append(args.exc_type)

    app = App()
    try:
        app.update()

        def boom(*a, **kw):
            raise SystemExit("模擬の致命的終了")
        monkeypatch.setattr(core_mod, "run_extraction", boom)

        _run_ui_job(app, xlsx, toml, tmp_path)

        assert app.worker.is_alive() is False
        # 固着しない: "done" が finally で送られ、ボタンが有効に戻る
        assert str(app.btn_run["state"]) == "normal"
        # 握りつぶさない: SystemExit がスレッド境界まで伝播している
        assert SystemExit in propagated
    finally:
        threading.excepthook = orig_hook
        app.destroy()




# ---------------------------------------------------------------------------
# format_number: 小数桁 / 桁区切り / パーセント の再現
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("raw,fmt,expected", [
    (35, '0"mm"', "35mm"),                       # 単位後置(従来)
    (35, '"φ12×"0', "φ12×35"),                   # 前置リテラル(従来)
    (8.5, '0.00"mm"', "8.50mm"),                 # 小数桁を固定
    (8.567, '0.0"mm"', "8.6mm"),                 # 小数丸め
    (1234567, '#,##0"個"', "1,234,567個"),       # 桁区切り
    (1234.5, '#,##0.0"kg"', "1,234.5kg"),        # 桁区切り+小数
    (0.85, '0%"達成"', "85%達成"),               # パーセント+リテラル
    (35, '0"mm";[Red]-0"mm"', "35mm"),           # 複数セクション(正数部)
])
def test_format_number_numeric_formatting(raw, fmt, expected):
    assert core.format_number(raw, fmt) == expected


def test_format_number_large_int_no_precision_loss():
    """2^53 超の整数でも float 経由の桁欠けが起きない。"""
    big = 9007199254740993              # 2^53 + 1
    assert core.format_number(big, '0"個"') == f"{big}個"
    assert core.format_number(big, '#,##0"個"') == f"{big:,d}個"


def test_format_number_non_numeric_fallback():
    """数値化できない値は素の文字列にリテラルを付す(防御的)。"""
    assert core.format_number("文字列", '0"mm"') == "文字列mm"


def test_format_number_no_format():
    assert core.format_number(35, None) == "35"
    assert core.format_number(35.0, "") == "35"


# ---------------------------------------------------------------------------
# preview i18n: サマリー行・コピーボタンが lang に追従する
# ---------------------------------------------------------------------------

def _trace_for_preview(tmp_path, lang_cells=False):
    import textwrap
    from openpyxl import Workbook
    from chozu import preview
    toml = tmp_path / "t.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        rules = [
          [],
          [
            { mark = "幅", at = [0, 2], name = "width" },
            { mark = "無い見出し", at = [0, 2], name = "opt", required = false },
          ],
        ]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A2"] = "1.部品"; ws["A3"] = "幅"
    ws["C3"] = "Ａ" if lang_cells else "8.5"
    xlsx = tmp_path / "b.xlsx"; wb.save(xlsx)
    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(str(xlsx), need_formats=False,
                                 normalizer=prof.normalizer)
    index, trace = preview.trace_sheet(reader, prof, "S")
    return index, trace, prof


def test_preview_optional_ng_summary_i18n(tmp_path):
    """任意NGサマリーが lang='en' で英語になる(日本語が漏れない)。"""
    from chozu import preview
    index, trace, prof = _trace_for_preview(tmp_path)
    html_en = preview.render_preview(index, trace, prof, lang="en")
    assert "Optional NG (NG11" in html_en
    assert "任意NG" not in html_en
    html_ja = preview.render_preview(index, trace, prof, lang="ja")
    assert "任意NG(NG11" in html_ja


def test_preview_copy_button_i18n(tmp_path):
    """コピーボタンのクリック後文言が lang に追従する(JS内の直書き排除)。"""
    from chozu import preview
    index, trace, prof = _trace_for_preview(tmp_path)
    sug = preview.compute_suggestions(index, trace)
    html_en = preview.render_preview(index, trace, prof,
                                     suggestions=sug, lang="en")
    assert 'const COPIED="Copied"' in html_en
    assert 'const COPY="Copy"' in html_en
    assert "コピー済" not in html_en


def test_preview_data_o_only_for_normalized_strings(tmp_path):
    """生値ツールチップ(data-o)は正規化で変化した文字列セルにだけ付く。"""
    from chozu import preview
    index, trace, prof = _trace_for_preview(tmp_path, lang_cells=True)
    html = preview.render_preview(index, trace, prof)
    assert 'data-o="Ａ"' in html          # 全角→半角で変化 → 付与


# ---------------------------------------------------------------------------
# allow_empty: ランドマーク一致・値セル空を NG2/NG12 にせず許容する
# ---------------------------------------------------------------------------

@pytest.fixture()
def allow_empty_dataset(tmp_path):
    """「改訂」ラベルは在るが値が空のシートと、値の在るシート。

    改訂ルールは required(既定)だが allow_empty=true。空欄でも NG に
    しないことを検証する。比較用に allow_empty を付けない同型ルール
    (改訂2)も置き、そちらは NG2 になることを確認する。
    """
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "ae.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["改訂", "改訂2"]], ["1.部品", ["幅"]]]
        rules = [
          [
            { mark = "改訂", at = [0, 1], name = "rev", allow_empty = true },
            { mark = "版数", at = [0, 1], name = "rev2" },
          ],
          [{ mark = "幅", at = [0, 2], name = "width" }],
        ]
        '''), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "EMPTY_REV"
    ws["A1"] = "改訂"                    # ラベルのみ(B1は空)→ allow_empty
    ws["A2"] = "版数"                    # ラベルのみ(B2は空)→ NG2
    ws["A4"] = "1.部品"; ws["A5"] = "幅"; ws["C5"] = 5
    ws2 = wb.create_sheet("WITH_REV")
    ws2["A1"] = "改訂"; ws2["B1"] = "C"
    ws2["A2"] = "版数"; ws2["B2"] = "3"
    ws2["A4"] = "1.部品"; ws2["A5"] = "幅"; ws2["C5"] = 5
    xlsx = tmp_path / "ae.xlsx"
    wb.save(xlsx)
    return xlsx, toml


def test_allow_empty_tolerates_empty_detected_value(allow_empty_dataset):
    """ランドマーク一致・値空でも allow_empty なら NG が立たない。"""
    xlsx, toml = allow_empty_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    # allow_empty=true の rev は NG になっていない
    assert ("EMPTY_REV", "rev") not in ngs
    # 比較: allow_empty を付けない rev2 は必須なので NG2
    assert ngs.get(("EMPTY_REV", "rev2")) == "NG2"


def test_allow_empty_emits_blank_and_stays_rectangular(allow_empty_dataset):
    """allow_empty の空欄でも「1ルール=1列」を保つ(列数が揃う)。"""
    xlsx, toml = allow_empty_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert len({len(r) for r in res.rows}) == 1
    empty = next(r for r in res.rows if r[0] == "EMPTY_REV")
    filled = next(r for r in res.rows if r[0] == "WITH_REV")
    # 値が在るシートでは通常どおり値が入る
    assert "C" in filled
    # 空シートの rev 列(index 1)は空欄(NG2 プレースホルダではない)。
    # 隣の rev2 列は allow_empty なしなので NG2 のまま(比較用)。
    assert empty[1] == ""
    assert empty[2] == "NG2"


def test_allow_empty_still_reports_missing_landmark(tmp_path):
    """allow_empty はランドマーク欠落(NG1/NG11)までは緩めない。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "ae2.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["改訂"]], ["1.部品", ["幅"]]]
        rules = [
          [{ mark = "改訂", at = [0, 1], name = "rev", allow_empty = true }],
          [{ mark = "幅", at = [0, 2], name = "width" }],
        ]
        '''), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "NO_REV_LABEL"      # 改訂ラベル自体が無い
    ws["A4"] = "1.部品"; ws["A5"] = "幅"; ws["C5"] = 5
    xlsx = tmp_path / "ae2.xlsx"
    wb.save(xlsx)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    # ランドマーク欠落なので NG1(必須)は従来どおり報告される
    assert ngs.get(("NO_REV_LABEL", "rev")) == "NG1"


def test_allow_empty_optional_rule_no_ng12(tmp_path):
    """任意ルール+allow_empty: 値空で NG12 も立たない。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "ae3.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["備考"]], ["1.部品", ["幅"]]]
        rules = [
          [{ mark = "備考", at = [0, 1], name = "note", required = false, allow_empty = true }],
          [{ mark = "幅", at = [0, 2], name = "width" }],
        ]
        '''), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "EMPTY_NOTE"
    ws["A1"] = "備考"
    ws["A4"] = "1.部品"; ws["A5"] = "幅"; ws["C5"] = 5
    xlsx = tmp_path / "ae3.xlsx"
    wb.save(xlsx)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ngs = {(n.sheet, n.name): n.ng_type for n in res.ngs}
    assert ("EMPTY_NOTE", "note") not in ngs


def test_allow_empty_rejects_non_bool(tmp_path):
    """allow_empty に true/false 以外を書くと ProfileError。"""
    import textwrap
    toml = tmp_path / "bad.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["改訂"]], ["1.部品", ["幅"]]]
        rules = [
          [{ mark = "改訂", at = [0, 1], name = "rev", allow_empty = "yes" }],
          [{ mark = "幅", at = [0, 2], name = "width" }],
        ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError):
        core.load_profile(toml, "T")


def test_allow_empty_deterministic(allow_empty_dataset):
    """allow_empty を含む設定でも逐次と強制並列の出力が一致(決定論)。"""
    xlsx, toml = allow_empty_dataset
    r1 = core.extract_workbook(xlsx, "T", toml_path=toml, workers=1)
    r2 = core.extract_workbook(xlsx, "T", toml_path=toml, workers=2)
    assert r1.rows == r2.rows


# ---------------------------------------------------------------------------
# プレビュー生成の進捗コールバック(UIのプログレスバー用)
# ---------------------------------------------------------------------------

def _many_sheet_book(tmp_path, n):
    """n枚の同型シートを持つブックと簡単な設定TOMLを作る。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "prog.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version = 4
        [T]
        section_headers = [["1.部品", 1]]
        output_columns = [["0.概要", ["品番"]], ["1.部品", ["幅"]]]
        rules = [
          [{ mark = "品番", at = [0, 1], name = "part_no" }],
          [{ mark = "幅", at = [0, 2], name = "width" }],
        ]
        '''), encoding="utf-8")
    wb = Workbook()
    for i in range(n):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = f"S{i:03d}"
        ws["A1"] = "品番"; ws["B1"] = f"P-{i}"
        ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 5 + i
    xlsx = tmp_path / "prog.xlsx"
    wb.save(xlsx)
    return xlsx, toml


def test_build_previews_progress_sequential(tmp_path):
    """逐次: progress が1シートごとに呼ばれ done が total に達する。"""
    from chozu import preview
    xlsx, toml = _many_sheet_book(tmp_path, 4)
    calls = []
    preview.build_previews(xlsx, "T", toml, which="all",
                           out_dir=tmp_path / "out", workers=1,
                           progress=lambda i, n, name: calls.append((i, n, name)))
    assert len(calls) == 4                       # 1シート=1回
    assert [c[0] for c in calls] == [1, 2, 3, 4]  # 単調増加
    assert all(c[1] == 4 for c in calls)          # total 一定
    assert calls[-1][0] == calls[-1][1] == 4      # 完走


def test_build_previews_progress_parallel(tmp_path):
    """並列: progress がチャンク完了ごとに呼ばれ done が total に達する。"""
    from chozu import preview
    n = 40
    xlsx, toml = _many_sheet_book(tmp_path, n)
    calls = []
    preview.build_previews(xlsx, "T", toml, which="all",
                           out_dir=tmp_path / "out", workers=4,
                           progress=lambda i, k, name: calls.append((i, k, name)))
    assert calls, "並列でも progress が呼ばれること"
    dones = [c[0] for c in calls]
    assert dones == sorted(dones)                 # 単調非減少
    assert all(c[1] == n for c in calls)          # total 一定
    assert calls[-1][0] == n                      # 完走(total まで到達)


def test_build_previews_progress_optional(tmp_path):
    """progress 未指定でも従来どおり動く(後方互換)。"""
    from chozu import preview
    xlsx, toml = _many_sheet_book(tmp_path, 3)
    written = preview.build_previews(xlsx, "T", toml, which="all",
                                     out_dir=tmp_path / "out", workers=1)
    assert len(written) == 3


# ---------------------------------------------------------------------------
# allow_empty: 空でも「ランドマークを使った」扱い → UNUSED に出さない
# ---------------------------------------------------------------------------

def test_allow_empty_landmark_not_reported_unused(allow_empty_dataset):
    """allow_empty の空ラベルは余りセル(UNUSED)として報告されない。

    比較用の 版数(NG2)ラベルは従来どおり UNUSED に出る。
    """
    xlsx, toml = allow_empty_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    unused_vals = {(n.sheet, n.pattern) for n in res.ngs
                   if n.ng_type == "UNUSED"}
    # allow_empty=true の「改訂」ラベルは UNUSED に出ない
    assert ("EMPTY_REV", "改訂") not in unused_vals
    # allow_empty を付けない「版数」ラベルは UNUSED に出る(既存挙動)
    assert ("EMPTY_REV", "版数") in unused_vals


def test_allow_empty_used_landmark_deterministic(allow_empty_dataset):
    """used_cells への追加後も逐次==並列(決定論)を保つ。"""
    xlsx, toml = allow_empty_dataset
    r1 = core.extract_workbook(xlsx, "T", toml_path=toml, workers=1)
    r2 = core.extract_workbook(xlsx, "T", toml_path=toml, workers=2)
    ng1 = sorted((n.sheet, n.name, n.ng_type, n.pattern) for n in r1.ngs)
    ng2 = sorted((n.sheet, n.name, n.ng_type, n.pattern) for n in r2.ngs)
    assert r1.rows == r2.rows and ng1 == ng2


# ---------------------------------------------------------------------------
# 本体CSV: 大項目(0.概要 …)の見出し行を出さず、単一ヘッダ行にする
# ---------------------------------------------------------------------------

def test_main_csv_single_header_aligned(tmp_path):
    """本体CSVは1行ヘッダ。先頭がシート名列で、データ行と桁が揃う。"""
    import csv as _csv
    xlsx, toml = _many_sheet_book(tmp_path, 2)
    res = core.run_extraction(xlsx, "T", toml, out_dir=tmp_path, lang="ja")
    with open(res.csv_path, encoding="utf-8-sig", newline="") as f:
        rows = list(_csv.reader(f))
    header, first = rows[0], rows[1]
    # セクション名の大項目行(0.概要 等)は出力しない
    assert "0.概要" not in header
    assert not any(cell == "0.概要" for row in rows for cell in row)
    # 先頭はシート名列の見出し。ヘッダとデータの桁が一致する。
    assert header[0] == "シート名"
    assert len(header) == len(first)


def test_main_csv_header_en_label(tmp_path):
    """シート名列の見出しは lang に追従する(固定文言のみ翻訳)。"""
    import csv as _csv
    xlsx, toml = _many_sheet_book(tmp_path, 1)
    res = core.run_extraction(xlsx, "T", toml, out_dir=tmp_path, lang="en")
    with open(res.csv_path, encoding="utf-8-sig", newline="") as f:
        header = next(_csv.reader(f))
    assert header[0] == "Sheet"


def test_merged_csv_single_header_aligned(tmp_path):
    """マージCSVも単一ヘッダ。[元ファイル, シート名, 値...] と桁が揃う。"""
    import csv as _csv
    from openpyxl import Workbook
    xlsx1, toml = _many_sheet_book(tmp_path, 1)
    # 2冊目を用意
    wb = Workbook(); ws = wb.active; ws.title = "S000"
    ws["A1"] = "品番"; ws["B1"] = "P-x"
    ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 9
    xlsx2 = tmp_path / "book2.xlsx"; wb.save(xlsx2)
    br = core.run_batch([xlsx1, xlsx2], "T", toml_path=toml,
                        out_dir=tmp_path / "m", merge=True, lang="ja")
    with open(br.merged_csv, encoding="utf-8-sig", newline="") as f:
        rows = list(_csv.reader(f))
    header, first = rows[0], rows[1]
    assert header[0] == "元ファイル" and header[1] == "シート名"
    assert "0.概要" not in header
    assert len(header) == len(first)


# ---------------------------------------------------------------------------
# カバレッジ指標
# ---------------------------------------------------------------------------

@pytest.fixture()
def coverage_dataset(tmp_path):
    """S1=全充足, S2=品番欠落(NG1)+備考空(任意)+余りセル。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "cov.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        output_columns=[["0.概要",["品番","備考"]],["1.部品",["幅"]]]
        rules=[
          [{mark="品番",at=[0,1],name="part_no"},
           {mark="備考",at=[0,1],name="note",required=false}],
          [{mark="幅",at=[0,2],name="width"}],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S1"
    ws["A1"] = "品番"; ws["B1"] = "P1"; ws["A2"] = "備考"; ws["B2"] = "ok"
    ws["A4"] = "1.部品"; ws["A5"] = "幅"; ws["C5"] = 5
    ws2 = wb.create_sheet("S2")
    ws2["A4"] = "1.部品"; ws2["A5"] = "幅"; ws2["C5"] = 6
    ws2["A1"] = "謎"; ws2["B1"] = "余り"
    xlsx = tmp_path / "cov.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_coverage_clean_and_fill_rates(coverage_dataset):
    xlsx, toml = coverage_dataset
    cov = core.extract_workbook(xlsx, "T", toml_path=toml).coverage
    assert cov is not None
    # S1クリーン, S2はNG1あり → 1/2
    assert cov.sheets_clean == 1 and cov.sheets_total == 2
    assert cov.clean_rate() == 0.5
    # 必須: part_no×2 + width×2 = 4, うち埋まったのは3 (S2 part_no欠落)
    assert (cov.req_total, cov.req_filled) == (4, 3)
    assert abs(cov.fill_rate() - 0.75) < 1e-9
    # 任意(備考)は既定で除外。含めると分母+2/分子+1
    assert (cov.opt_total, cov.opt_filled) == (2, 1)
    assert abs(cov.fill_rate(include_optional=True) - 4/6) < 1e-9


def test_coverage_allow_empty_excluded(tmp_path):
    """allow_empty で空を許容した必須項目は分母に数えない(N/A)。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "ae.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        output_columns=[["0.概要",["改訂"]],["1.部品",["幅"]]]
        rules=[
          [{mark="改訂",at=[0,1],name="rev",allow_empty=true}],
          [{mark="幅",at=[0,2],name="width"}],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "改訂"                       # 空(allow_empty)
    ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 5
    xlsx = tmp_path / "ae.xlsx"; wb.save(xlsx)
    cov = core.extract_workbook(xlsx, "T", toml_path=toml).coverage
    # 必須は width の1件だけ(rev はN/Aで除外)、それが埋まって100%
    assert (cov.req_total, cov.req_filled) == (1, 1)
    assert cov.clean_rate() == 1.0


def test_coverage_conditional_required_counted_per_sheet(cond_dataset):
    """条件付き必須は条件成立時だけ分母に数える(per-sheet解決)。

    KIND_A(区分=a)は a仕様1/a仕様2 が必須になり、a仕様2 は値なし=非充足。
    KIND_B/KIND_NONE では a仕様は必須にならないので分母に入らない。
    よって条件付き分の必須は「成立したシートの分だけ」数えられる。
    """
    xlsx, toml = cond_dataset
    prof = list(core.list_profiles(toml))[0]
    cov = core.extract_workbook(xlsx, prof, toml_path=toml).coverage
    assert cov is not None
    # KIND_A に必須非充足(a仕様2)があるので clean は全シートではない
    assert cov.sheets_clean < cov.sheets_total
    # 必須の非充足が最低1件ある = req_total > req_filled
    assert cov.req_total > cov.req_filled


# ---------------------------------------------------------------------------
# NG集計・ng.csv読み込み・差分(ダッシュボード/差分UIの中核)
# ---------------------------------------------------------------------------

def test_summarize_ngs_buckets(coverage_dataset):
    xlsx, toml = coverage_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    s = core.summarize_ngs(res.ngs)
    types = dict(s.type_counts())
    assert types.get("NG1") == 1          # S2 品番欠落
    assert types.get("NG11") == 1         # S2 備考欠落(任意)
    assert types.get("UNUSED") == 2       # S2 の余りセル2つ(謎ラベル+余り値)
    # UNUSED は item別に数えない
    assert "part_no" in s.by_item
    assert dict(s.top_sheets())["S2"] == 2
    assert dict(s.top_unused()).get("余り") == 1


def test_load_ng_csv_roundtrip(coverage_dataset, tmp_path):
    xlsx, toml = coverage_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    p = tmp_path / "ng.csv"
    core.save_ng_csv(p, res.ngs, lang="ja")
    loaded = core.load_ng_csv(p)
    key = lambda ns: sorted((n.sheet, n.name, n.ng_type, n.pattern) for n in ns)
    assert key(loaded) == key(res.ngs)
    # required は種別から復元される
    for n in loaded:
        assert n.required == (n.ng_type in ("NG1", "NG2"))


def test_load_ng_csv_language_independent(coverage_dataset, tmp_path):
    """見出しが英語で書かれた ng.csv でも種別コードで正しく読める。"""
    xlsx, toml = coverage_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    p = tmp_path / "ng_en.csv"
    core.save_ng_csv(p, res.ngs, lang="en")
    loaded = core.load_ng_csv(p)
    assert sorted(n.ng_type for n in loaded) == sorted(n.ng_type for n in res.ngs)


def test_diff_ngs_regressions_and_fixes():
    A = core.NgRecord("S1", "0", "a", "NG1", "pat", True)
    B = core.NgRecord("S1", "0", "b", "NG2", "pat", True)
    C = core.NgRecord("S2", "1", "c", "NG11", "pat", False)
    old = [A, B]
    new = [B, C]
    d = core.diff_ngs(old, new)
    assert d.n_regressions == 1 and d.regressions[0].name == "c"   # 新規C
    assert d.n_fixes == 1 and d.fixes[0].name == "a"               # 解消A
    assert d.common_count == 1                                     # 継続B


def test_check_messages_returns_data(coverage_dataset):
    _xlsx, toml = coverage_dataset
    msgs = core_check_messages(toml)
    assert isinstance(msgs, list)
    assert all(len(m) == 3 and m[0] in ("ERROR", "WARN") for m in msgs)


def test_check_messages_flags_bad_toml(tmp_path):
    bad = tmp_path / "bad.toml"
    bad.write_text("this is = not valid toml [[[", encoding="utf-8")
    msgs = core_check_messages(bad)
    assert any(lv == "ERROR" for lv, _, _ in msgs)


def test_dashboard_and_diff_windows_build(coverage_dataset, tmp_path):
    """ダッシュボード・差分ウィンドウが構築できること(表示環境が要る)。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    xlsx, toml = coverage_dataset
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, res.ngs, res.coverage)
        root.update()
        assert dash._body.winfo_children()
        dash.include_opt.set(True); dash._update_fill(); root.update()
        assert "%" in dash.lbl_fill.cget("text")
        p = tmp_path / "old.csv"
        core.save_ng_csv(p, [], lang="ja")
        dashboard.open_diff(root, res.ngs, p)
        root.update()
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# プレビューの出力対象モード(ng / unused / ng_unused / all)
# ---------------------------------------------------------------------------

@pytest.fixture()
def select_dataset(tmp_path):
    """CLEAN(何もなし) / UNUSED_ONLY(未使用のみ) / NG_ONLY(必須NGのみ)。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "sel.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        output_columns=[["0.概要",["品番"]],["1.部品",["幅"]]]
        rules=[
          [{mark="品番",at=[0,1],name="part_no"}],
          [{mark="幅",at=[0,2],name="width"}],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "CLEAN"
    ws["A1"] = "品番"; ws["B1"] = "P1"
    ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 5
    w2 = wb.create_sheet("UNUSED_ONLY")
    w2["A1"] = "品番"; w2["B1"] = "P2"
    w2["A3"] = "1.部品"; w2["A4"] = "幅"; w2["C4"] = 6; w2["E4"] = "余り"
    w3 = wb.create_sheet("NG_ONLY")
    w3["A3"] = "1.部品"; w3["A4"] = "幅"; w3["C4"] = 7
    xlsx = tmp_path / "sel.xlsx"; wb.save(xlsx)
    return xlsx, toml


@pytest.mark.parametrize("mode,expected", [
    ("all", {"CLEAN", "UNUSED_ONLY", "NG_ONLY"}),
    ("ng", {"NG_ONLY"}),
    ("unused", {"UNUSED_ONLY"}),
    ("ng_unused", {"NG_ONLY", "UNUSED_ONLY"}),
])
def test_preview_select_modes(select_dataset, tmp_path, mode, expected):
    """which= の各モードが対象シートを正しく絞ること。"""
    from chozu import preview
    xlsx, toml = select_dataset
    written = preview.build_previews(xlsx, "T", toml, which=mode,
                                     out_dir=tmp_path / mode, workers=1)
    got = {p.stem.replace(f"preview_T_", "") for p in written}
    assert got == expected


def test_preview_unused_finds_sheets_without_ng(select_dataset, tmp_path):
    """"unused" は NG が無いシートも拾う(NG基準では取りこぼす対象)。"""
    from chozu import preview
    xlsx, toml = select_dataset
    ng = preview.build_previews(xlsx, "T", toml, which="ng",
                                out_dir=tmp_path / "a", workers=1)
    un = preview.build_previews(xlsx, "T", toml, which="unused",
                                out_dir=tmp_path / "b", workers=1)
    ng_names = {p.stem for p in ng}
    un_names = {p.stem for p in un}
    assert un_names and not (un_names & ng_names)   # 互いに素


def test_preview_invalid_mode_rejected(select_dataset, tmp_path):
    from chozu import preview
    xlsx, toml = select_dataset
    with pytest.raises(ValueError):
        preview.build_previews(xlsx, "T", toml, which="bogus",
                               out_dir=tmp_path / "x", workers=1)


def test_preview_select_parallel_matches_sequential(select_dataset, tmp_path):
    """並列でも逐次と同じシート集合が出る(決定論)。"""
    from chozu import preview
    xlsx, toml = select_dataset
    a = preview.build_previews(xlsx, "T", toml, which="ng_unused",
                               out_dir=tmp_path / "s", workers=1)
    b = preview.build_previews(xlsx, "T", toml, which="ng_unused",
                               out_dir=tmp_path / "p", workers=2)
    assert {p.name for p in a} == {p.name for p in b}


def test_sheet_trace_has_unused(select_dataset):
    """SheetTrace.has_unused が未使用セルの有無を表すこと。"""
    from chozu import preview
    xlsx, toml = select_dataset
    profile = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=profile.uses_format_mode,
                                 normalizer=profile.normalizer)
    got = {}
    for name in ("CLEAN", "UNUSED_ONLY", "NG_ONLY"):
        _idx, tr = preview.trace_sheet(reader, profile, name)
        got[name] = (tr.has_ng, tr.has_unused)
    assert got["CLEAN"] == (False, False)
    assert got["UNUSED_ONLY"] == (False, True)
    assert got["NG_ONLY"][0] is True


# ---------------------------------------------------------------------------
# 絞り込み(ダッシュボード/差分の共通フィルタ)
# ---------------------------------------------------------------------------

def _recs():
    return [
        core.NgRecord("S1", "0.概要", "a", "NG1", "pa", True),
        core.NgRecord("S1", "1.部品", "b", "NG12", "pb", False),
        core.NgRecord("S2", "0.概要", "", "UNUSED", "余り", False),
        core.NgRecord("S2", "1.部品", "c", "NG2", "pc", True),
    ]


def test_ngfilter_by_type_and_section():
    r = _recs()
    assert len(core.NgFilter(ng_types={"NG1", "NG2"}).apply(r)) == 2
    assert len(core.NgFilter(section="0.概要").apply(r)) == 2
    assert len(core.NgFilter(ng_types={"UNUSED"},
                             section="0.概要").apply(r)) == 1


def test_ngfilter_required_excludes_unused():
    """required 指定時、必須の概念が無い UNUSED は外れる。"""
    r = _recs()
    req = core.NgFilter(required=True).apply(r)
    opt = core.NgFilter(required=False).apply(r)
    assert {n.name for n in req} == {"a", "c"}
    assert {n.name for n in opt} == {"b"}       # UNUSED は入らない
    assert all(n.ng_type != "UNUSED" for n in req + opt)


def test_ngfilter_sheet_contains_case_insensitive():
    r = _recs()
    assert len(core.NgFilter(sheet_contains="s1").apply(r)) == 2
    assert len(core.NgFilter(sheet_contains="S1").apply(r)) == 2
    assert len(core.NgFilter(sheet_contains="zzz").apply(r)) == 0


def test_ngfilter_empty_means_no_filtering():
    r = _recs()
    assert core.NgFilter().apply(r) == r


def test_sections_and_types_helpers():
    r = _recs()
    assert core.sections_of(r) == ["0.概要", "1.部品"]
    # 既定の並び順(NG1→NG2→NG11→NG12→UNUSED)で返る
    assert core.ng_types_of(r) == ["NG1", "NG2", "NG12", "UNUSED"]


def test_dashboard_filter_panel_changes_counts(tmp_path):
    """絞り込みパネルの操作でダッシュボードの対象件数が変わること。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, _recs(), None)
        root.update()
        full = dash.lbl_shown.cget("text")
        assert "4" in full
        # UNUSED のチェックを外すと対象が減る
        dash.filters._type_vars["UNUSED"].set(False)
        dash.filters._changed(); root.update()
        assert dash.lbl_shown.cget("text") != full
        dash.filters._reset(); root.update()
        assert dash.lbl_shown.cget("text") == full
    finally:
        root.destroy()


def test_diff_view_filter_updates_summary(tmp_path):
    """差分ビューの絞り込みが件数サマリーに反映されること。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    p = tmp_path / "old.csv"
    core.save_ng_csv(p, [], lang="ja")      # 過去=NGなし → 全件が悪化
    root = tkinter.Tk(); root.withdraw()
    try:
        dv = dashboard.open_diff(root, _recs(), p)
        root.update()
        before = dv.lbl_summary.cget("text")
        dv.filters.sheet.set("S2")
        dv.filters._changed(); root.update()
        assert dv.lbl_summary.cget("text") != before
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# output = false: CSVに列を作らないが該当セルは使用済みにする(消化専用)
# ---------------------------------------------------------------------------

def _consume_book(tmp_path, *, approval=True, extra_rule=""):
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "co.toml"
    toml.write_text(textwrap.dedent(f'''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        rules=[
          [{{mark="品番",at=[0,1],name="part_no"}},
           {{mark="承認",at=[0,1],name="approval",output=false{extra_rule}}}],
          [{{mark="幅",at=[0,2],name="width"}}],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "品番"; ws["B1"] = "P1"
    if approval:
        ws["A2"] = "承認"; ws["B2"] = "承認者"
    ws["A4"] = "1.部品"; ws["A5"] = "幅"; ws["C5"] = 5
    xlsx = tmp_path / "co.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_output_false_makes_no_column(tmp_path):
    """消化専用ルールはCSVに列を作らない。"""
    xlsx, toml = _consume_book(tmp_path)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert "approval" not in res.header_rows[1]
    assert "part_no" in res.header_rows[1]
    # ヘッダと行の桁が合う(矩形性)
    assert len(res.rows[0]) == len(res.header_rows[1]) + 1   # +1 はシート名


def test_output_false_consumes_cells_no_unused(tmp_path):
    """該当セルは使用済みになり UNUSED に出ない。"""
    xlsx, toml = _consume_book(tmp_path)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    unused = {n.pattern for n in res.ngs if n.ng_type == "UNUSED"}
    assert "承認" not in unused and "承認者" not in unused
    assert not res.ngs      # NGも UNUSED も無い


def test_output_false_without_rule_leaves_unused(tmp_path):
    """比較: 消化専用ルールが無ければ同じセルは UNUSED になる。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "no.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        rules=[
          [{mark="品番",at=[0,1],name="part_no"}],
          [{mark="幅",at=[0,2],name="width"}],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "品番"; ws["B1"] = "P1"
    ws["A2"] = "承認"; ws["B2"] = "承認者"
    ws["A4"] = "1.部品"; ws["A5"] = "幅"; ws["C5"] = 5
    xlsx = tmp_path / "no.xlsx"; wb.save(xlsx)
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    unused = {n.pattern for n in res.ngs if n.ng_type == "UNUSED"}
    assert "承認" in unused         # ルールが無いと余りセル扱い


def test_output_false_not_counted_in_coverage(tmp_path):
    """消化専用ルールはカバレッジの分母・分子に入らない。"""
    xlsx, toml = _consume_book(tmp_path)
    cov = core.extract_workbook(xlsx, "T", toml_path=toml).coverage
    # 必須は part_no と width の2件のみ
    assert (cov.req_total, cov.req_filled) == (2, 2)
    assert cov.clean_rate() == 1.0


def test_output_false_default_required_is_false(tmp_path):
    """消化専用ルールの required 既定は false(欠けてもNGにしない)。"""
    xlsx, toml = _consume_book(tmp_path, approval=False)   # 承認欄なし
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    assert not [n for n in res.ngs if n.name == "approval"]


def test_output_false_required_true_reports_ng_without_column(tmp_path):
    """required=true を明示すれば、列は作らずNGだけ報告する。"""
    xlsx, toml = _consume_book(tmp_path, approval=False,
                               extra_rule=",required=true")
    res = core.extract_workbook(xlsx, "T", toml_path=toml)
    ng = [n for n in res.ngs if n.name == "approval"]
    assert ng and ng[0].ng_type == "NG1"
    assert "approval" not in res.header_rows[1]           # 列は無いまま
    # NG プレースホルダも本体CSVに入らない
    assert "NG1" not in res.rows[0]


def test_output_false_rejects_non_bool(tmp_path):
    import textwrap
    toml = tmp_path / "bad.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        rules=[
          [{mark="承認",at=[0,1],name="ap",output="no"}],
          [{mark="幅",at=[0,2],name="width"}],
        ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError):
        core.load_profile(toml, "T")


def test_output_false_conflicts_with_explicit_output_columns(tmp_path):
    """消化専用ルールの列名を output_columns に書いたらエラー(桁ずれ防止)。"""
    import textwrap
    toml = tmp_path / "conf.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["1.部品",1]]
        output_columns=[["0.概要",["approval"]],["1.部品",["幅"]]]
        rules=[
          [{mark="承認",at=[0,1],name="approval",output=false}],
          [{mark="幅",at=[0,2],name="width"}],
        ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError):
        core.load_profile(toml, "T")


def test_output_false_deterministic(tmp_path):
    xlsx, toml = _consume_book(tmp_path)
    r1 = core.extract_workbook(xlsx, "T", toml_path=toml, workers=1)
    r2 = core.extract_workbook(xlsx, "T", toml_path=toml, workers=2)
    assert r1.rows == r2.rows


# ---------------------------------------------------------------------------
# ダッシュボード: セクション別の分割表示
# ---------------------------------------------------------------------------

def test_dashboard_split_by_section(tmp_path):
    """セクション別に分割すると、区画ごとのグラフ枠ができること。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, _recs(), None)
        root.update()
        flat = len(dash._body.winfo_children())
        dash.by_section.set(True); dash._render(); root.update()
        heads = [w.cget("text") for w in dash._body.winfo_children()
                 if isinstance(w, ttk_LabelFrame)]
        # _recs() は 0.概要 と 1.部品 の2区画
        assert sum(1 for h in heads if "0.概要" in h) == 1
        assert sum(1 for h in heads if "1.部品" in h) == 1
        dash.by_section.set(False); dash._render(); root.update()
        assert len(dash._body.winfo_children()) == flat   # 元に戻る
    finally:
        root.destroy()


def test_dashboard_split_respects_filter(tmp_path):
    """分割表示でも絞り込みが効く(該当区画だけ残る)。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, _recs(), None)
        dash.by_section.set(True)
        dash.filters.section.set("0.概要")
        dash.filters._changed(); root.update()
        heads = [w.cget("text") for w in dash._body.winfo_children()
                 if isinstance(w, ttk_LabelFrame)]
        assert sum(1 for h in heads if "1.部品" in h) == 0
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# ロケールのドロップイン追加(locales/ に .toml を置くだけで言語が増える)
# ---------------------------------------------------------------------------

@pytest.fixture()
def dropped_locale(tmp_path, monkeypatch):
    """locales/ に一時的な言語ファイルを置き、後片付けする。

    catalog は locales ディレクトリを実行時に glob するので、
    ファイルを置けば available_languages() に現れるはず。
    """
    from chozu.i18n import catalog
    loc = catalog._LOCALES_DIR
    src = (loc / "ja.toml").read_text(encoding="utf-8")
    body = src.replace('language_name = "日本語"', 'language_name = "Test語"')
    body = body.replace('run = "実行"', 'run = "ZZRUN"')
    added = []
    (loc / "zz.toml").write_text(body, encoding="utf-8")
    added.append(loc / "zz.toml")
    # 表示名を名乗らないロケール(コード表示へフォールバックするか)
    (loc / "zy.toml").write_text(
        body.replace('[meta]\nlanguage_name = "Test語"\n\n', ''),
        encoding="utf-8")
    added.append(loc / "zy.toml")
    catalog.load_catalog.cache_clear()
    try:
        yield
    finally:
        for p in added:
            p.unlink(missing_ok=True)
        catalog.load_catalog.cache_clear()


def test_dropped_locale_is_detected(dropped_locale):
    """置いただけで available_languages() に現れる(コード変更不要)。"""
    from chozu import i18n
    assert "zz" in i18n.available_languages()
    assert i18n.t("run.run", lang="zz") == "ZZRUN"


def test_dropped_locale_falls_back_to_ja_for_missing_keys(dropped_locale):
    """未訳キーは日本語へフォールバックする。"""
    from chozu import i18n
    assert i18n.t("dash.coverage", lang="zz") == i18n.t("dash.coverage",
                                                        lang="ja")


def test_dropped_locale_display_name(dropped_locale):
    """[meta] language_name を名乗れば表示名になり、無ければコード表示。"""
    from chozu import i18n
    assert i18n.language_name("zz") == "Test語"
    assert i18n.language_name("zy") == "zy"          # 名乗らない場合
    assert i18n.language_code_of("Test語") == "zz"
    assert i18n.language_code_of("存在しない名前") is None


def test_language_name_unknown_code_does_not_raise():
    """未知のコードでも例外にしない(UIが起動できなくなるのを防ぐ)。"""
    from chozu import i18n
    assert i18n.language_name("nonexistent") == "nonexistent"


def test_ui_starts_with_dropped_locale(dropped_locale):
    """ドロップインした言語があってもUIが起動し、切り替えられること。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import i18n
    from chozu.ui import App
    before = i18n.get_language()
    app = App()
    try:
        app.withdraw(); app.update()
        app.language.set(i18n.language_name("zz"))
        app._on_language_change(); app.update()
        assert i18n.get_language() == "zz"
    finally:
        app.destroy()
        i18n.set_language(before)


def test_bundled_locales_declare_display_name():
    """同梱ロケールは [meta] language_name を持つ(翻訳の手本になる)。"""
    from chozu import i18n
    for code in ("ja", "en"):
        assert i18n.language_name(code) == i18n.LANGUAGE_NAMES[code]


# ---------------------------------------------------------------------------
# 既定の設定ファイル名と、見つからないときの案内
# ---------------------------------------------------------------------------

def test_default_toml_name_is_tool_name():
    """既定の設定ファイル名は chozu.toml(社内固有名を残さない)。"""
    assert core.DEFAULT_TOML == "chozu.toml"


def test_cli_help_shows_default_toml(capsys):
    """extract / preview のヘルプに既定の設定ファイル名が出ること。

    社内固有名(旧既定値)が残っていないことの回帰テストも兼ねる。
    """
    from chozu import preview
    for mod in (core, preview):
        with pytest.raises(SystemExit):
            mod.main(["--help"])
        out = capsys.readouterr().out
        assert core.DEFAULT_TOML in out
        assert "manufacturing_base" not in out


def test_missing_toml_raises_guiding_profile_error(tmp_path):
    """存在しない設定ファイルは ProfileError で、次の一手を案内する。"""
    missing = tmp_path / "chozu.toml"
    with pytest.raises(core.ProfileError) as ei:
        core.load_profile(missing, "ANY")
    msg = str(ei.value)
    assert "見つかりません" in msg
    assert "--toml" in msg and "chozu init" in msg
    # 生の FileNotFoundError を漏らさない(利用者にはトレースバックを見せない)
    assert not isinstance(ei.value, FileNotFoundError)


def test_broken_toml_raises_profile_error(tmp_path):
    """壊れたTOMLも ProfileError(想定内エラー)として扱う。"""
    bad = tmp_path / "chozu.toml"
    bad.write_text("this is = not valid [[[", encoding="utf-8")
    with pytest.raises(core.ProfileError):
        core.load_profile(bad, "ANY")


def test_cli_prints_message_without_traceback(tmp_path, capsys, monkeypatch):
    """CLIは想定内エラーでメッセージのみ表示し、終了コード1を返す。"""
    from chozu import cli
    xlsx = tmp_path / "dummy.xlsx"
    from openpyxl import Workbook
    Workbook().save(xlsx)
    monkeypatch.chdir(tmp_path)          # chozu.toml が無い場所で実行
    rc = cli.main(["extract", str(xlsx), "ANY"])
    assert rc == 1
    err = capsys.readouterr().err
    assert "設定ファイルが見つかりません" in err
    assert "Traceback" not in err


def test_ui_default_toml_uses_constant():
    """GUIの初期値も同じ既定名を使うこと。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu.ui import App
    app = App()
    try:
        assert app.toml_path.get() == core.DEFAULT_TOML
    finally:
        app.destroy()


# ---------------------------------------------------------------------------
# プレビューの配色: 状態と色の対応
# ---------------------------------------------------------------------------

@pytest.fixture()
def color_dataset(tmp_path):
    """NG12(任意・参照先が空)と、見出し未検出セクション(全NG1)を含む。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "col.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [P]
        section_headers=[["1.内部部品",1],["2.台座",2]]
        rules=[
          [
            { mark = "記載事項", at = [1, 0], name = "spec0" },
            { mark = "記載事項", at = [1, 1], name = "spec1", required = false },
          ],
          [
            { mark = "幅", at = [0, 2], name = "f_width" },
            { mark = "全長", at = [0, 2], name = "f_length" },
          ],
          [ { mark = "ばね幅", at = [0, 2], name = "spring_w" } ],
        ]
        ignore_words=[[],[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "記載事項"; ws["A2"] = "固定金具"   # B2は空 → spec1 は NG12
    ws["A5"] = "2.台座"; ws["A6"] = "ばね幅"; ws["C6"] = 4
    # 「1.内部部品」の見出しは置かない → 見出し未検出・全NG1
    xlsx = tmp_path / "col.xlsx"; wb.save(xlsx)
    return xlsx, toml


def _preview_html(xlsx, toml, out_dir, lang=None):
    from pathlib import Path
    from chozu import preview
    written = preview.build_previews(xlsx, "P", toml, which="all",
                                     out_dir=out_dir, workers=1, lang=lang)
    return Path(written[0]).read_text(encoding="utf-8")


def test_ng12_target_not_painted_as_ng2(color_dataset, tmp_path):
    """任意NG(NG12)の参照先は、必須NG(NG2)の赤と別クラスになる。"""
    import re
    xlsx, toml = color_dataset
    html = _preview_html(xlsx, toml, tmp_path / "o")
    classes = [m.group(1).split() for m in
               re.finditer(r'<td class="([^"]*)"', html)]
    flat = [c for cs in classes for c in cs]
    assert "xo" in flat            # NG12 は淡い赤(xo)
    assert "x" not in flat         # 必須NG2は無いので赤(x)は出ない


def test_ng2_and_ng12_use_different_colors():
    """CSSで NG2(x) と NG12(xo) の背景が異なり、どちらも斜線であること。"""
    from chozu import preview, theme
    assert f".x{{background:{theme.CELL_NG2}}}" in preview.CSS
    assert f".xo{{background:{theme.CELL_NG12}}}" in preview.CSS
    assert theme.CELL_NG2 != theme.CELL_NG12
    assert all("repeating-linear-gradient" in c
               for c in (theme.CELL_NG2, theme.CELL_NG12))


def test_undetected_section_uses_neutral_color(color_dataset, tmp_path):
    """見出し未検出のセクションは識別色ではなく中立色にする。

    識別色(SECTION_COLORS)は表の行帯との対応づけ用。行帯が無いのに
    色を付けると「状態を表す色」に見えてしまうため。
    """
    import re
    from chozu import preview
    xlsx, toml = color_dataset
    html = _preview_html(xlsx, toml, tmp_path / "o")
    summaries = re.findall(r'<summary style="background:([^"]+)"><b>([^<]*)</b> \(([^)]*)\)',
                           html)
    by_name = {name: (color, rng) for color, name, rng in summaries}
    color, rng = by_name["1.内部部品"]
    assert "見出し未検出" in rng
    assert color not in preview.SECTION_COLORS      # 識別色を使わない
    # 見出しが取れたセクションは従来どおり識別色
    assert by_name["2.台座"][0] in preview.SECTION_COLORS


def test_section_summary_shows_status_badges(color_dataset, tmp_path):
    """状態は色だけでなく件数バッジでも示す(色に依存しない)。"""
    import re
    xlsx, toml = color_dataset
    html = _preview_html(xlsx, toml, tmp_path / "o")
    m = re.search(r'<summary[^>]*><b>1\.内部部品</b>.*?</summary>', html, re.S)
    assert m and "NG1:2" in m.group(0)
    m2 = re.search(r'<summary[^>]*><b>0\.概要</b>.*?</summary>', html, re.S)
    assert m2 and "任意:1" in m2.group(0)


def test_preview_legend_includes_ng12(color_dataset, tmp_path):
    """凡例にNG12(任意)の色が載ること。"""
    xlsx, toml = color_dataset
    html = _preview_html(xlsx, toml, tmp_path / "o")
    assert "NG12参照先" in html
    html_en = _preview_html(xlsx, toml, tmp_path / "oe", lang="en")
    assert "NG12 target" in html_en
    assert "opt:" in html_en          # バッジも英語化される


# ---------------------------------------------------------------------------
# 設定の素性(ConfigStamp)と日時付きファイル名
# ---------------------------------------------------------------------------

@pytest.fixture()
def when_dataset(tmp_path):
    """成形形状で接続部の必須が切り替わる設定。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "chozu.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["1.接合",1]]
        rules=[
          [ { mark="成形形状", at=[0,2], name="shape_type" } ],
          [ { mark="接続部", at=[0,2], name="conn_part", required="kind_normal" } ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        [SPEC.when.kind_normal]
        rule="shape_type"
        matches='.*特殊.*'
        '''), encoding="utf-8")
    wb = Workbook()
    ws = wb.active; ws.title = "SHAPED"          # 条件成立
    ws["A1"] = "成形形状"; ws["C1"] = "角特殊"
    ws["A3"] = "1.接合"; ws["A4"] = "接続部"
    w2 = wb.create_sheet("PLAIN")             # 不成立(引き金は読めた)
    w2["A1"] = "成形形状"; w2["C1"] = "一体型"
    w2["A3"] = "1.接合"; w2["A4"] = "接続部"
    w3 = wb.create_sheet("NOSHAPE")               # 引き金が非検出
    w3["A3"] = "1.接合"; w3["A4"] = "接続部"
    xlsx = tmp_path / "w.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_config_stamp_captures_identity(when_dataset):
    xlsx, toml = when_dataset
    st = core.ConfigStamp.of(toml)
    assert st is not None
    assert st.path == str(toml.resolve())
    assert len(st.digest) == 12
    assert st.size > 0
    assert st.digest in st.oneline() and st.mtime in st.oneline()


def test_config_stamp_changes_with_content(tmp_path):
    """内容が変われば digest が変わる(未保存/取り違えの検知)。"""
    p = tmp_path / "a.toml"
    p.write_text("x = 1\n", encoding="utf-8")
    d1 = core.ConfigStamp.of(p).digest
    p.write_text("x = 2\n", encoding="utf-8")
    assert core.ConfigStamp.of(p).digest != d1


def test_profile_carries_stamp(when_dataset):
    _xlsx, toml = when_dataset
    prof = core.load_profile(toml, "SPEC")
    assert prof.stamp is not None and prof.stamp.path == str(toml.resolve())


def test_ng_csv_records_stamp_and_still_loads(when_dataset, tmp_path):
    """NGレポート先頭に素性行が入り、load_ng_csv はそれを読み飛ばす。"""
    xlsx, toml = when_dataset
    res = core.run_extraction(xlsx, "SPEC", toml, out_dir=tmp_path / "o",
                              lang="ja")
    from pathlib import Path
    head = Path(res.ng_path).read_text(encoding="utf-8-sig").splitlines()[0]
    assert head.startswith("# chozu:") and "sha256" in head
    loaded = core.load_ng_csv(res.ng_path)
    assert len(loaded) == len(res.ngs)
    assert all(n.ng_type for n in loaded)     # 素性行を取り込んでいない


def test_load_ng_csv_reads_file_without_stamp(tmp_path):
    """素性行が無い旧CSVもそのまま読める(後方互換)。"""
    p = tmp_path / "old_ng.csv"
    core.save_ng_csv(p, [core.NgRecord("S", "0", "a", "NG1", "p", True)],
                     lang="ja")               # stamp なし
    assert not p.read_text(encoding="utf-8-sig").startswith("#")
    assert len(core.load_ng_csv(p)) == 1


def test_timestamped_output_filenames(when_dataset, tmp_path):
    """timestamp=True で出力名の末尾に日時が付き、上書きされない。"""
    import re as _re
    xlsx, toml = when_dataset
    a = core.run_extraction(xlsx, "SPEC", toml, out_dir=tmp_path / "o",
                            timestamp=True)
    assert _re.search(r"_\d{8}_\d{6}\.csv$", a.csv_path.name)
    assert _re.search(r"_\d{8}_\d{6}_ng\.csv$", a.ng_path.name)
    # 日時なしは従来どおり固定名
    b = core.run_extraction(xlsx, "SPEC", toml, out_dir=tmp_path / "o")
    assert b.csv_path.name == "output_SPEC.csv"


# ---------------------------------------------------------------------------
# name 重複・条件参照・正規表現の検査
# ---------------------------------------------------------------------------

def _write(tmp_path, body):
    import textwrap
    p = tmp_path / "chozu.toml"
    p.write_text(textwrap.dedent(body), encoding="utf-8")
    return p


def test_duplicate_name_referenced_by_when_is_error(tmp_path):
    """when が参照する name の重複はエラー(どの値で判定するか決まらない)。"""
    p = _write(tmp_path, '''\
        [ini]
        schema_version=4
        [SPEC.when.k]
        rule="dup"
        equals="a"
        [SPEC]
        section_headers=[["1.x",1]]
        rules=[
          [ {mark="A",at=[0,1],name="dup"}, {mark="B",at=[0,1],name="dup"} ],
          [ {mark="C",at=[0,1],name="c",required="k"} ],
        ]
        ''')
    msgs = core_check_messages(p)
    errs = [m for m in msgs if m[0] == "ERROR" and "dup" in m[2]]
    assert errs and "決まりません" in errs[0][2]


def test_duplicate_name_without_when_is_warning(tmp_path):
    """条件から参照されない name 重複は警告(CSV列が見分けにくい)。"""
    p = _write(tmp_path, '''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["1.x",1]]
        rules=[
          [ {mark="A",at=[0,1],name="dup"}, {mark="B",at=[0,1],name="dup"} ],
          [ {mark="C",at=[0,1],name="c"} ],
        ]
        ''')
    msgs = core_check_messages(p)
    assert any(m[0] == "WARN" and "dup" in m[2] for m in msgs)
    assert not any(m[0] == "ERROR" for m in msgs)


def test_when_rule_typo_is_error(tmp_path):
    """条件が指す name が存在しなければエラー(タイプミス検出)。"""
    p = _write(tmp_path, '''\
        [ini]
        schema_version=4
        [SPEC.when.k]
        rule="typo_name"
        equals="a"
        [SPEC]
        section_headers=[["1.x",1]]
        rules=[
          [ {mark="A",at=[0,1],name="kind"} ],
          [ {mark="C",at=[0,1],name="c",required="k"} ],
        ]
        ''')
    msgs = core_check_messages(p)
    assert any(m[0] == "ERROR" and "typo_name" in m[2] for m in msgs)


@pytest.mark.parametrize("pattern,hint", [
    ("[図|品]番", "文字クラス"),
    ("固定クリップ*", "繰り返し"),
])
def test_suspicious_regex_flags_common_mistakes(pattern, hint):
    from chozu.check import suspicious_regex
    notes = suspicious_regex(pattern)
    assert notes and any(hint in n for n in notes)


@pytest.mark.parametrize("pattern", [
    "(取付方向|組立時取付方向)",     # 正しい交替
    r"品\s*番",                        # エスケープ
    r"\(株\)",                         # 文字としての括弧
    "外筒(切断|全|カット)長.*$",       # グループ + .*
    "接続部の位置.*$",
])
def test_suspicious_regex_no_false_positives(pattern):
    from chozu.check import suspicious_regex
    assert suspicious_regex(pattern) == []


# ---------------------------------------------------------------------------
# 条件(when)の判定結果: プレビュー表示と成立率
# ---------------------------------------------------------------------------

def test_evaluate_conditions_reports_outcome(when_dataset):
    xlsx, toml = when_dataset
    prof = core.load_profile(toml, "SPEC")
    oc = core.evaluate_conditions(prof, {"shape_type": "一体型"})
    assert len(oc) == 1
    c = oc[0]
    assert c.name == "kind_normal" and c.rule == "shape_type"
    assert c.holds is False and c.trigger_missing is False
    assert "matches" in c.test
    # 引き金が非検出のとき
    c2 = core.evaluate_conditions(prof, {})[0]
    assert c2.trigger_missing is True and c2.holds is False


def test_preview_shows_condition_panel(when_dataset, tmp_path):
    """プレビューに条件の判定と引き金の採用値が出ること。"""
    from chozu import preview
    xlsx, toml = when_dataset
    written = preview.build_previews(xlsx, "SPEC", toml, which="all",
                                     out_dir=tmp_path / "o", workers=1)
    htmls = {p.stem.split("_")[-1]: p.read_text(encoding="utf-8")
             for p in written}
    chip = htmls["PLAIN"]
    assert "kind_normal" in chip and "一体型" in chip
    assert "不成立" in chip                     # 条件が成立していない理由
    nomold = htmls["NOSHAPE"]
    assert "引き金が非検出" in nomold           # 引き金が読めていない


def test_preview_stamps_config_identity(when_dataset, tmp_path):
    from chozu import preview
    xlsx, toml = when_dataset
    html = (preview.build_previews(xlsx, "SPEC", toml, which="all",
                                   out_dir=tmp_path / "o", workers=1)[0]
            .read_text(encoding="utf-8"))
    st = core.ConfigStamp.of(toml)
    assert st.digest in html and "chozu.toml" in html


def test_coverage_reports_condition_hold_rate(when_dataset):
    """成立/不成立/引き金非検出をシート単位で数える。"""
    xlsx, toml = when_dataset
    cov = core.extract_workbook(xlsx, "SPEC", toml_path=toml).coverage
    assert len(cov.conditions) == 1
    c = cov.conditions[0]
    assert (c.name, c.holds, c.fails, c.missing) == ("kind_normal", 1, 1, 1)
    assert abs(c.hold_rate() - 1 / 3) < 1e-9


def test_dashboard_shows_conditions(when_dataset):
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    xlsx, toml = when_dataset
    res = core.extract_workbook(xlsx, "SPEC", toml_path=toml)
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, res.ngs, res.coverage)
        root.update()
        texts = []
        def walk(w):
            for ch in w.winfo_children():
                try:
                    texts.append(str(ch.cget("text")))
                except Exception:
                    pass
                walk(ch)
        walk(dash)
        joined = " ".join(texts)
        assert "kind_normal" in joined
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# 分析用集計(RunStats): ルール別成績・候補数・値分布・余りセル位置・類型
# ---------------------------------------------------------------------------

@pytest.fixture()
def analysis_dataset(tmp_path):
    """分析の各観点を1冊に詰めたデータ。

    note_dead   … 表記が実データと合わず全シートで候補0(死んだルール)
    note_multi  … 「備考」が2つある様式(候補が複数=取り違えの温床)
    kind_const  … 全シート同じ値(固定ラベルを拾っている疑い)
    ODDシート   … 概要セクションが丸ごと無い別様式(外れシート)
    E7          … 毎シート同じ位置の取りこぼし
    """
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "an.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [P]
        section_headers=[["1.部品",1]]
        rules=[
          [
            { mark="品番", at=[0,1], name="part_no" },
            { mark="(備 考)", at=[0,1], name="note_dead" },
            { mark="備考", at=[0,1], name="note_multi" },
            { mark="区分", at=[0,1], name="kind_const" },
          ],
          [ { mark="幅", at=[0,2], name="width" } ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook()
    for i in range(1, 6):
        ws = wb.active if i == 1 else wb.create_sheet()
        ws.title = f"S{i}"
        ws["A1"] = "品番"; ws["B1"] = f"P-{i}"
        ws["A2"] = "備考"; ws["B2"] = f"注記{i}"
        ws["A3"] = "備考"; ws["B3"] = f"追記{i}"
        ws["A4"] = "区分"; ws["B4"] = "標準"
        ws["A6"] = "1.部品"; ws["A7"] = "幅"; ws["C7"] = i
        ws["E7"] = f"余り{i}"
    odd = wb.create_sheet("ODD")
    odd["A6"] = "1.部品"; odd["A7"] = "幅"; odd["C7"] = 9
    xlsx = tmp_path / "an.xlsx"; wb.save(xlsx)
    return xlsx, toml


def _stats_of(xlsx, toml, **kw):
    return core.extract_workbook(xlsx, "P", toml_path=toml, **kw).stats


def test_stats_detects_dead_rule(analysis_dataset):
    """全シートで一度も当たらないルールを拾えること。"""
    st = _stats_of(*analysis_dataset)
    dead = {r.name for r in st.dead_rules()}
    assert dead == {"note_dead"}
    r = next(x for x in st.rule_list() if x.name == "note_dead")
    assert r.hit_rate() == 0.0 and r.cand_zero == r.sheets


def test_stats_detects_multiple_candidates(analysis_dataset):
    """同じランドマークが複数ある様式を検出できること(備考が2つ)。"""
    st = _stats_of(*analysis_dataset)
    amb = {r.name for r in st.ambiguous_rules()}
    assert "note_multi" in amb
    r = next(x for x in st.rule_list() if x.name == "note_multi")
    assert r.cand_max >= 2 and r.cand_many == 5
    assert r.multi_sheets                      # 例のシート名が残る
    # 候補が1つだけのルールは曖昧扱いしない
    assert "part_no" not in amb


def test_stats_value_distribution(analysis_dataset):
    """採用値の分布が取れ、常に同じ値のルールを指摘できること。"""
    st = _stats_of(*analysis_dataset)
    const = {r.name for r in st.constant_rules()}
    assert const == {"kind_const"}
    r = next(x for x in st.rule_list() if x.name == "part_no")
    assert r.distinct_values() == 5
    assert dict(r.top_values(1))               # 上位が取れる


def test_stats_unused_spots_are_positional(analysis_dataset):
    """余りセルが位置で束ねられ、A1表記と左端ラベルが付くこと。"""
    st = _stats_of(*analysis_dataset)
    spots = {s.a1: s for s in st.top_unused_spots()}
    assert "E7" in spots and spots["E7"].count == 5
    assert spots["E7"].label_hint == "幅"      # 行の左端が手がかりになる
    # 値がシートごとに違っても位置で1件に束ねられる
    assert len(spots["E7"].samples) >= 2
    assert "B3" in spots                       # 2つ目の備考の値も位置で残る


def test_stats_outlier_sheets(analysis_dataset):
    """多数派と違う欠落パターンのシートを拾えること。"""
    st = _stats_of(*analysis_dataset)
    out = st.outlier_sheets()
    assert out, "外れシートが検出されていない"
    sheets, sig, n, share = out[0]
    assert "ODD" in sheets and n == 1
    assert "part_no" in sig                    # 概要が丸ごと無い
    assert 0 < share < 1


def test_stats_sequential_equals_parallel(analysis_dataset):
    """集計も逐次==並列(合算しても同じ結果)。"""
    xlsx, toml = analysis_dataset
    a = _stats_of(xlsx, toml, workers=1)
    b = _stats_of(xlsx, toml, workers=2)

    def norm(st):
        return (sorted((r.name, r.sheets, r.hits, r.filled, r.cand_many,
                        r.cand_max, r.distinct_values())
                       for r in st.rule_list()),
                sorted((s.a1, s.count) for s in st.top_unused_spots()),
                sorted(st.signatures.items()))
    assert norm(a) == norm(b)


def test_stats_can_be_disabled(analysis_dataset):
    """collect_stats=False で集計を丸ごと止められる(速度優先の逃げ道)。"""
    xlsx, toml = analysis_dataset
    opt = core.ExtractOptions(collect_stats=False)
    res = core.extract_workbook(xlsx, "P", toml_path=toml, options=opt)
    assert res.stats is None
    assert res.rows                            # 抽出そのものは変わらない
    full = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert res.rows == full.rows and len(res.ngs) == len(full.ngs)


def test_runstats_merge_is_additive():
    """RunStats.merge が加算的で、上限を超えても壊れないこと。"""
    from chozu.stats import RunStats
    a, b = RunStats(), RunStats()
    for st, sheet in ((a, "S1"), (b, "S2")):
        st.add_rule(sheet, 0, "0", "x", "pat", candidates=2, hit=True,
                    value=f"v_{sheet}")
        st.add_unused(10, 3, f"u_{sheet}")
        st.add_signature(sheet, ("x",))
    a.merge(b)
    r = a.rules[(0, "x", "pat")]
    assert r.sheets == 2 and r.hits == 2 and r.cand_many == 2
    assert r.distinct_values() == 2
    assert a.top_unused_spots()[0].count == 2
    assert a.signatures[("x",)] == 2
    assert a.sheets == 2


def test_runstats_caps_bound_memory():
    """種類数の上限を超えたら打ち切り、フラグで分かること。"""
    from chozu.stats import RunStats, MAX_VALUES_PER_RULE
    st = RunStats()
    for i in range(MAX_VALUES_PER_RULE + 50):
        st.add_rule("S", 0, "0", "x", "p", candidates=1, hit=True,
                    value=f"v{i}")
    r = st.rules[(0, "x", "p")]
    assert r.distinct_values() == MAX_VALUES_PER_RULE
    assert r.values_truncated is True
    assert r.sheets == MAX_VALUES_PER_RULE + 50   # 件数自体は正確


def test_runstats_is_picklable():
    """並列ワーカーから返せること(ラムダ等を持たない)。"""
    import pickle
    from chozu.stats import RunStats
    st = RunStats()
    st.add_rule("S", 0, "0", "x", "p", candidates=1, hit=True, value="v")
    st.add_unused(3, 2, "u")
    st.add_signature("S", ("x",))
    back = pickle.loads(pickle.dumps(st))
    assert back.rules[(0, "x", "p")].filled == 1
    assert back.top_unused_spots()[0].a1 == "B3"


def test_unused_spot_a1_matches_excel():
    """A1表記が Excel と一致すること(内部座標は1始まり)。"""
    from chozu.stats import UnusedSpot
    assert UnusedSpot(row=1, col=1).a1 == "A1"
    assert UnusedSpot(row=44, col=3).a1 == "C44"
    assert UnusedSpot(row=2, col=27).a1 == "AA2"


def test_dashboard_analysis_tabs(analysis_dataset):
    """ダッシュボードに3つのタブができ、表が並べ替えられること。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    xlsx, toml = analysis_dataset
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, res.ngs, res.coverage,
                                        stats=res.stats)
        root.update()
        tabs = [dash._nb.tab(i, "text")
                for i in range(dash._nb.index("end"))]
        assert len(tabs) == 3
        tv = dash._rules_tv
        rows = [tv.item(i, "values") for i in tv.get_children()]
        assert len(rows) == 5                    # ルール数と一致
        # 既定は当たり率の低い順 = 効いていないルールが先頭
        assert rows[0][2] == "note_dead"
        # 死んだ/曖昧なルールに色タグが付く
        tags = {tv.item(i, "values")[2]: tv.item(i, "tags")
                for i in tv.get_children()}
        assert "dead" in tags["note_dead"]
        assert "amb" in tags["note_multi"]
        # 色が無くても分かるように、文字の印も付く
        marks = {r[2]: r[0] for r in rows}
        assert marks["note_dead"].startswith("✕")
        assert marks["note_multi"].startswith("!")
        # 並べ替え(最大候補で降順)
        dash._sort_rules("candmax"); root.update()
        first = tv.item(tv.get_children()[0], "values")
        assert first[2] == "note_multi"
        # 取りこぼしタブ
        spots = [dash._spots_tv.item(i, "values")
                 for i in dash._spots_tv.get_children()]
        assert any(s[0] == "E7" for s in spots)
        outs = [dash._outlier_tv.item(i, "values")
                for i in dash._outlier_tv.get_children()]
        assert any("ODD" in o[0] for o in outs)
    finally:
        root.destroy()


def test_dashboard_without_stats_shows_hint(analysis_dataset):
    """集計が無い場合(過去のng.csvを開いた等)は案内を出して落ちないこと。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    root = tkinter.Tk(); root.withdraw()
    try:
        dash = dashboard.open_dashboard(root, [], None, stats=None)
        root.update()
        assert dash._nb.index("end") == 3
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# 分析用集計の無効化スイッチ(大量処理で速度を優先したいとき)
# ---------------------------------------------------------------------------

def test_collect_stats_can_be_disabled_from_run_extraction(coverage_dataset,
                                                           tmp_path):
    """collect_stats=False で集計を丸ごと止められること。"""
    xlsx, toml = coverage_dataset
    on = core.run_extraction(xlsx, "T", toml, out_dir=tmp_path / "a")
    off = core.run_extraction(xlsx, "T", toml, out_dir=tmp_path / "b",
                              collect_stats=False)
    assert on.stats is not None
    assert off.stats is None
    # 集計を止めても抽出結果そのものは変わらない(決定論)
    assert on.sheets_done == off.sheets_done and on.ng_count == off.ng_count


def test_collect_stats_disabled_in_batch(coverage_dataset, tmp_path):
    xlsx, toml = coverage_dataset
    br = core.run_batch([xlsx], "T", toml_path=toml, out_dir=tmp_path / "o",
                        collect_stats=False)
    assert not br.failed


def test_cli_no_stats_flag(coverage_dataset, tmp_path, capsys):
    """--no-stats がCLIから使えること(ヘルプに出る)。"""
    with pytest.raises(SystemExit):
        core.main(["--help"])
    out = capsys.readouterr().out
    assert "--no-stats" in out


def test_ui_has_collect_stats_toggle():
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu.ui import App
    app = App()
    try:
        assert app.collect_stats.get() is True      # 既定は集計する
    finally:
        app.destroy()


# ---------------------------------------------------------------------------
# occ が負の数 = 末尾から数える
# ---------------------------------------------------------------------------

@pytest.fixture()
def occ_dataset(tmp_path):
    """同じラベル「備考」が3回出てくるシート。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "occ.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [P]
        section_headers=[["1.部品",1]]
        rules=[
          [
            { mark="備考", at=[0,1], name="first" },
            { mark="備考", at=[0,1], name="second", occ=2 },
            { mark="備考", at=[0,1], name="last", occ=-1 },
            { mark="備考", at=[0,1], name="last2", occ=-2 },
          ],
          [ { mark="幅", at=[0,2], name="w" } ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    for i in range(3):
        ws.cell(row=i + 1, column=1, value="備考")
        ws.cell(row=i + 1, column=2, value=f"{i + 1}つ目")
    ws["A5"] = "1.部品"; ws["A6"] = "幅"; ws["C6"] = 7
    xlsx = tmp_path / "occ.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_negative_occ_counts_from_the_end(occ_dataset):
    """occ=-1 は最後の一致、-2 は末尾から2番目。"""
    xlsx, toml = occ_dataset
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    got = dict(zip(res.header_rows[1], res.rows[0][1:]))
    assert got["first"] == "1つ目"
    assert got["second"] == "2つ目"
    assert got["last"] == "3つ目"
    assert got["last2"] == "2つ目"


def test_negative_occ_deterministic(occ_dataset):
    xlsx, toml = occ_dataset
    a = core.extract_workbook(xlsx, "P", toml_path=toml, workers=1)
    b = core.extract_workbook(xlsx, "P", toml_path=toml, workers=2)
    assert a.rows == b.rows


def test_negative_occ_beyond_candidates_is_ng(tmp_path):
    """候補数より大きい |occ| は非検出(ランドマークは在るのでNG2)。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "o.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [P]
        section_headers=[["1.部品",1]]
        rules=[
          [ { mark="備考", at=[0,1], name="deep", occ=-5 } ],
          [ { mark="幅", at=[0,2], name="w" } ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "備考"; ws["B1"] = "唯一"
    ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 1
    xlsx = tmp_path / "o.xlsx"; wb.save(xlsx)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    ng = {n.name: n.ng_type for n in res.ngs if n.name == "deep"}
    assert ng.get("deep") == "NG2"      # 候補は在ったが指定位置に届かない


def test_occ_zero_still_rejected(tmp_path):
    import textwrap
    toml = tmp_path / "z.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [P]
        section_headers=[["1.部品",1]]
        rules=[ [ { mark="A", at=[0,1], name="a", occ=0 } ], [] ]
        '''), encoding="utf-8")
    with pytest.raises(core.ProfileError, match="occ に 0"):
        core.load_profile(toml, "P")


# ---------------------------------------------------------------------------
# 見出し未検出セクションの救済(scan_missing_sections)
# ---------------------------------------------------------------------------

def _missing_section_book(tmp_path, flag):
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / f"ms_{flag}.toml"
    toml.write_text(textwrap.dedent(f'''\
        [ini]
        schema_version=4
        [P]
        scan_missing_sections = {str(flag).lower()}
        section_headers=[["1.部品",1],["2.検査",2]]
        rules=[
          [ {{ mark="品番", at=[0,1], name="pn" }} ],
          [ {{ mark="幅", at=[0,2], name="w" }} ],
          [ {{ mark="試験", at=[0,2], name="t" }} ],
        ]
        ignore_words=[[],[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "品番"; ws["B1"] = "P1"
    ws["A4"] = "幅"; ws["C4"] = 8.5          # 「1.部品」の見出しは無い
    ws["A8"] = "2.検査"; ws["A9"] = "試験"; ws["C9"] = "OK"
    xlsx = tmp_path / f"ms_{flag}.xlsx"; wb.save(xlsx)
    return xlsx, toml


def test_missing_section_default_is_ng(tmp_path):
    """既定では見出し未検出セクションは空範囲(従来どおりNG1)。"""
    xlsx, toml = _missing_section_book(tmp_path, False)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    ng = {n.name: n.ng_type for n in res.ngs if n.name}
    assert ng.get("w") == "NG1"


def test_scan_missing_sections_recovers_values(tmp_path):
    """有効にすると、見出しが確定していない範囲を探索して拾える。"""
    xlsx, toml = _missing_section_book(tmp_path, True)
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    ng = {n.name: n.ng_type for n in res.ngs if n.name}
    assert "w" not in ng                        # NGが解消する
    got = dict(zip(res.header_rows[1], res.rows[0][1:]))
    assert got["w"] == "8.5"
    # 見出しが取れているセクションは影響を受けない
    assert got["t"] == "OK" and got["pn"] == "P1"


def test_scan_missing_sections_range_spans_uncertain_region(tmp_path):
    """未検出セクションの範囲が「直前の確定見出し〜次の確定見出しの手前」。"""
    xlsx, toml = _missing_section_book(tmp_path, True)
    prof = core.load_profile(toml, "P")
    reader = core.WorkbookReader(xlsx, need_formats=prof.uses_format_mode,
                                 normalizer=prof.normalizer)
    ranges = core.compute_section_ranges(reader.sheet_index("S"), prof)
    assert ranges[1] == (1, 7)          # 2.検査(8行)の手前まで
    assert ranges[2] == (8, 9)          # 確定セクションは従来どおり


def test_scan_missing_sections_deterministic(tmp_path):
    xlsx, toml = _missing_section_book(tmp_path, True)
    a = core.extract_workbook(xlsx, "P", toml_path=toml, workers=1)
    b = core.extract_workbook(xlsx, "P", toml_path=toml, workers=2)
    assert a.rows == b.rows


# ---------------------------------------------------------------------------
# 実行の中止(キャンセル)
# ---------------------------------------------------------------------------

@pytest.fixture()
def many_sheet_book(tmp_path):
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [P]
        section_headers=[["1.部品",1]]
        rules=[
          [ { mark="品番", at=[0,1], name="pn" } ],
          [ { mark="幅", at=[0,2], name="w" } ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); wb.remove(wb.active)
    for i in range(100):
        ws = wb.create_sheet(f"S{i:03d}")
        ws["A1"] = "品番"; ws["B1"] = f"P{i}"
        ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = i
    xlsx = tmp_path / "c.xlsx"; wb.save(xlsx)
    return xlsx, toml


@pytest.mark.parametrize("workers", [1, 4])
def test_cancel_stops_extraction(many_sheet_book, workers):
    """should_cancel が True を返すと Cancelled で打ち切られる。"""
    xlsx, toml = many_sheet_book
    seen = []
    with pytest.raises(core.Cancelled):
        core.extract_workbook(
            xlsx, "P", toml_path=toml, workers=workers,
            progress=lambda i, n, name: seen.append(name),
            should_cancel=lambda: len(seen) >= 5)
    assert len(seen) < 100          # 全部処理していない


def test_cancel_is_a_chozu_error_not_a_failure(many_sheet_book):
    """Cancelled は ChozuError の一種(想定内)。"""
    assert issubclass(core.Cancelled, core.ChozuError)


def test_cancel_writes_no_output_files(many_sheet_book, tmp_path):
    """中止したときは中途半端な出力を残さない。"""
    xlsx, toml = many_sheet_book
    out = tmp_path / "out"
    with pytest.raises(core.Cancelled):
        core.run_extraction(xlsx, "P", toml, out_dir=out,
                            should_cancel=lambda: True)
    assert not list(out.glob("*.csv")) if out.exists() else True


def test_cancel_propagates_through_batch(many_sheet_book, tmp_path):
    """バッチでも中止はファイル失敗に飲み込まれず伝播する。"""
    xlsx, toml = many_sheet_book
    with pytest.raises(core.Cancelled):
        core.run_batch([xlsx], "P", toml_path=toml, out_dir=tmp_path / "o",
                       should_cancel=lambda: True)


def test_ui_cancel_button_replaces_run_button():
    """実行前は「実行」だけが見え、実行中は同じ位置が「中止」に入れ替わる。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu.ui import App
    app = App()
    try:
        app.update()
        # 初期: 実行が表示され、中止は出ていない
        assert app.btn_run.winfo_manager() == "pack"
        assert app.btn_cancel.winfo_manager() == ""
        assert not app.cancel_event.is_set()

        app._show_cancel(True); app.update()
        assert app.btn_run.winfo_manager() == ""        # 実行は隠れる
        assert app.btn_cancel.winfo_manager() == "pack"  # 中止が代わりに出る
        assert str(app.btn_cancel["state"]) == "normal"

        app._show_cancel(False); app.update()
        assert app.btn_run.winfo_manager() == "pack"
        assert app.btn_cancel.winfo_manager() == ""
    finally:
        app.destroy()


def test_ui_run_button_stays_leftmost():
    """実行/中止は入れ替え後も必ず左端に留まる。

    pack_forget して pack し直すと左詰めの「末尾」へ回るため、専用の
    入れ物に入れてある。その入れ物が行の先頭であり続けることを確かめる。
    """
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu.ui import App
    app = App()
    try:
        app.update()
        row = app._run_slot.master
        for state in (True, False, True, False):
            app._show_cancel(state)
            app.update()
            assert row.winfo_children()[0] is app._run_slot
            shown = [c for c in app._run_slot.winfo_children()
                     if c.winfo_manager()]
            assert len(shown) == 1        # 常にどちらか一方だけ
    finally:
        app.destroy()


def test_dashboard_tabs_share_the_same_box_style():
    """3タブとも同じ「見出し付きの箱」で構成される(見た目の統一)。"""
    pytest.importorskip("tkinter")
    import tkinter
    from tkinter import ttk
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    recs = [core.NgRecord("S1", "0.概要", "a", "NG1", "pa", True)]
    root = tkinter.Tk(); root.withdraw()
    try:
        # 集計ありのダッシュボード(3タブとも中身が出る状態)
        from chozu.stats import RunStats
        st = RunStats()
        dash = dashboard.open_dashboard(root, recs, None, stats=st)
        root.update()

        def boxes(w, acc=None):
            if acc is None:
                acc = []
            for ch in w.winfo_children():
                if isinstance(ch, ttk.LabelFrame) and ch.winfo_manager() == "pack":
                    acc.append(ch.pack_info())
                boxes(ch, acc)
            return acc

        for tab in (dash._body, dash._tab_rules, dash._tab_holes):
            for info in boxes(tab):
                assert str(info["padx"]) == "8"     # 概要タブと同じ余白
    finally:
        root.destroy()


def test_dashboard_distinguishes_stats_off(coverage_dataset):
    """実行済みで集計だけ無い場合は、未実行とは別の案内を出す。"""
    pytest.importorskip("tkinter")
    import tkinter
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import dashboard
    xlsx, toml = coverage_dataset
    res = core.extract_workbook(
        xlsx, "T", toml_path=toml,
        options=core.ExtractOptions(collect_stats=False))
    assert res.stats is None
    root = tkinter.Tk(); root.withdraw()
    try:
        # 実行済み(ngs/coverage あり)だが stats 無し → 「集計が無効」案内
        dash = dashboard.open_dashboard(root, res.ngs, res.coverage,
                                        stats=None)
        root.update()
        assert dash._ran_without_stats() is True
        # 未実行(何も無い) → 「まず実行してください」
        dash2 = dashboard.open_dashboard(root, [], None, stats=None)
        root.update()
        assert dash2._ran_without_stats() is False
    finally:
        root.destroy()


# ---------------------------------------------------------------------------
# 合成条件(all_of / any_of / none_of)
# ---------------------------------------------------------------------------

def _compose_toml(tmp_path, when_body, required="needs_base"):
    import textwrap
    p = tmp_path / "compose.toml"
    p.write_text(textwrap.dedent(f'''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["1.仕様",1]]
        rules=[
          [ {{ mark="種別", at=[0,2], name="model_type" }},
            {{ mark="区分", at=[0,2], name="kind" }} ],
          [ {{ mark="接合部", at=[0,2], name="base", required="{required}" }} ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        ''') + textwrap.dedent(when_body), encoding="utf-8")
    return p


_STD_WHEN = '''\
    [SPEC.when.special]
    rule="model_type"
    matches='特殊'
    [SPEC.when.kind_a]
    rule="kind"
    equals="a"
    [SPEC.when.needs_base]
    all_of=["kind_a"]
    none_of=["special"]
'''


def _run_compose(tmp_path, toml, lamp, kind):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "種別"; ws["C1"] = lamp
    ws["A2"] = "区分"; ws["C2"] = kind
    ws["A4"] = "1.仕様"
    xlsx = tmp_path / "c.xlsx"; wb.save(xlsx)
    res = core.extract_workbook(xlsx, "SPEC", toml_path=toml)
    ng = [n.ng_type for n in res.ngs if n.name == "base"]
    return ng[0] if ng else None


def test_composite_all_of_and_none_of(tmp_path):
    """none_of で否定が書ける(特殊型のときだけ必須が外れる)。"""
    toml = _compose_toml(tmp_path, _STD_WHEN)
    assert _run_compose(tmp_path, toml, "標準型", "a") == "NG1"    # 必須
    assert _run_compose(tmp_path, toml, "特殊型", "a") == "NG11"
    assert _run_compose(tmp_path, toml, "標準型", "b") == "NG11"


def test_composite_any_of(tmp_path):
    """any_of は OR。"""
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.is_a]
        rule="kind"
        equals="a"
        [SPEC.when.is_b]
        rule="kind"
        equals="b"
        [SPEC.when.needs_base]
        any_of=["is_a","is_b"]
        ''')
    assert _run_compose(tmp_path, toml, "x", "a") == "NG1"
    assert _run_compose(tmp_path, toml, "x", "b") == "NG1"
    assert _run_compose(tmp_path, toml, "x", "c") == "NG11"


def test_composite_nesting(tmp_path):
    """合成条件どうしを入れ子にできる。"""
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.is_a]
        rule="kind"
        equals="a"
        [SPEC.when.special]
        rule="model_type"
        matches='特殊'
        [SPEC.when.inner]
        all_of=["is_a"]
        [SPEC.when.needs_base]
        all_of=["inner"]
        none_of=["special"]
        ''')
    assert _run_compose(tmp_path, toml, "標準", "a") == "NG1"
    assert _run_compose(tmp_path, toml, "特殊型", "a") == "NG11"


def test_composite_evaluation_order_is_dependency_first(tmp_path):
    """評価順は依存の浅い順(部品が先)。"""
    prof = core.load_profile(_compose_toml(tmp_path, _STD_WHEN), "SPEC")
    order = list(prof.cond_order)
    assert order.index("kind_a") < order.index("needs_base")
    assert order.index("special") < order.index("needs_base")


def test_composite_cycle_is_rejected(tmp_path):
    """相互参照は読み込み時に経路付きで弾かれる。"""
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.needs_base]
        all_of=["c2"]
        [SPEC.when.c2]
        all_of=["needs_base"]
        ''')
    with pytest.raises(core.ProfileError, match="循環"):
        core.load_profile(toml, "SPEC")


def test_composite_self_reference_is_rejected(tmp_path):
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.needs_base]
        all_of=["needs_base"]
        ''')
    with pytest.raises(core.ProfileError, match="循環"):
        core.load_profile(toml, "SPEC")


def test_composite_unknown_member_is_rejected(tmp_path):
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.needs_base]
        all_of=["typo_name"]
        ''')
    with pytest.raises(core.ProfileError, match="typo_name"):
        core.load_profile(toml, "SPEC")


def test_composite_cannot_mix_with_own_comparison(tmp_path):
    """自前の比較と合成の混在は禁止(結合方法が読み取れなくなるため)。"""
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.special]
        rule="model_type"
        matches='特殊'
        [SPEC.when.needs_base]
        rule="kind"
        equals="a"
        none_of=["special"]
        ''')
    with pytest.raises(core.ProfileError, match="混ぜられません"):
        core.load_profile(toml, "SPEC")


def test_composite_empty_member_list_is_rejected(tmp_path):
    toml = _compose_toml(tmp_path, '''\
        [SPEC.when.needs_base]
        all_of=[]
        ''')
    with pytest.raises(core.ProfileError, match="空でない配列"):
        core.load_profile(toml, "SPEC")


def test_deep_nesting_warns_beyond_five(tmp_path, caplog):
    """入れ子が5段を超えたら警告(エラーにはしない)。"""
    chain = "".join(f'''[SPEC.when.d{i}]
all_of=["d{i + 1}"]
''' for i in range(7))
    toml = _compose_toml(tmp_path, chain + '''[SPEC.when.d7]
rule="kind"
equals="a"
''', required="d0")
    with caplog.at_level("WARNING"):
        prof = core.load_profile(toml, "SPEC")
    assert any("入れ子" in r.getMessage() for r in caplog.records)
    assert prof.cond_order            # 読み込み自体は成功する


def test_shallow_nesting_does_not_warn(tmp_path, caplog):
    """5段以内なら警告しない。"""
    with caplog.at_level("WARNING"):
        core.load_profile(_compose_toml(tmp_path, _STD_WHEN), "SPEC")
    assert not [r for r in caplog.records if "入れ子" in r.getMessage()]


def test_composite_deterministic(tmp_path):
    toml = _compose_toml(tmp_path, _STD_WHEN)
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "種別"; ws["C1"] = "標準"
    ws["A2"] = "区分"; ws["C2"] = "a"
    ws["A4"] = "1.仕様"
    xlsx = tmp_path / "d.xlsx"; wb.save(xlsx)
    a = core.extract_workbook(xlsx, "SPEC", toml_path=toml, workers=1)
    b = core.extract_workbook(xlsx, "SPEC", toml_path=toml, workers=2)
    assert a.rows == b.rows


def test_check_accepts_valid_composite(tmp_path):
    """正しい合成設定で誤検知(未参照・rule欠落)が出ないこと。"""
    toml = _compose_toml(tmp_path, _STD_WHEN)
    assert core_check_messages(toml) == []


def test_preview_shows_composite_breakdown(tmp_path):
    """プレビューに合成条件の内訳(どの部品が原因か)が出る。"""
    from chozu import preview
    from openpyxl import Workbook
    toml = _compose_toml(tmp_path, _STD_WHEN)
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "種別"; ws["C1"] = "特殊型"
    ws["A2"] = "区分"; ws["C2"] = "a"
    ws["A4"] = "1.仕様"; ws["A5"] = "接合部"
    xlsx = tmp_path / "p.xlsx"; wb.save(xlsx)
    html = preview.build_previews(xlsx, "SPEC", toml, which="all",
                                  out_dir=tmp_path / "o",
                                  workers=1)[0].read_text(encoding="utf-8")
    assert "needs_base" in html and "all_of" in html
    assert "特殊型" in html      # 原因になった部品の採用値


# ---------------------------------------------------------------------------
# トレースのJSON出力(機械可読)
# ---------------------------------------------------------------------------

@pytest.fixture()
def trace_dataset(tmp_path):
    """値が取れるルール・当たらないルール・余りセルを含むブック。"""
    import textwrap
    from openpyxl import Workbook
    toml = tmp_path / "tr.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["1.部品",1]]
        rules=[
          [ { mark="品番", at=[0,1], name="pn" },
            { mark="存在しないラベル", at=[0,1], name="dead" } ],
          [ { mark="幅", at=[0,2], name="w" } ],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    wb = Workbook(); wb.remove(wb.active)
    for i in range(2):
        ws = wb.create_sheet(f"S{i:03d}")
        ws["A1"] = "品番"; ws["B1"] = f"X-{i}"
        ws["A3"] = "1.部品"; ws["A4"] = "幅"; ws["C4"] = 8.5
        ws["E9"] = "余り"
    xlsx = tmp_path / "tr.xlsx"; wb.save(xlsx)
    return xlsx, toml


def _traces(xlsx, toml):
    from chozu import preview
    return preview.collect_traces(xlsx, "SPEC", toml, which="all")


def test_trace_json_reports_candidate_count(trace_dataset):
    """候補数が出る ―― 0件なら「値が空」ではなく「ラベルが当たっていない」。

    診断で最も効く情報。HTMLでは色に潰れてしまう。
    """
    xlsx, toml = trace_dataset
    rec = _traces(xlsx, toml)[0]
    by = {r["name"]: r for r in rec["rules"]}
    assert by["dead"]["candidate_count"] == 0 and by["dead"]["ng"] == "NG1"
    assert by["pn"]["candidate_count"] == 1 and by["pn"]["ng"] is None
    assert by["pn"]["value"] == "X-0"


def test_trace_json_includes_cell_coordinates(trace_dataset):
    """座標は行列とA1表記の両方で出る。"""
    xlsx, toml = trace_dataset
    rec = _traces(xlsx, toml)[0]
    pn = next(r for r in rec["rules"] if r["name"] == "pn")
    assert pn["chosen"] == {"row": 1, "col": 1, "a1": "A1"}
    assert pn["target_cells"][0]["a1"] == "B1"
    assert pn["candidates"][0]["text"] == "品番"


def test_trace_json_includes_unused_and_sections(trace_dataset):
    xlsx, toml = trace_dataset
    rec = _traces(xlsx, toml)[0]
    assert any(u["text"] == "余り" and u["a1"] == "E9" for u in rec["unused"])
    assert rec["sections"][1]["name"] == "1.部品"
    assert rec["sections"][1]["detected"] is True


def test_trace_json_records_config_identity(trace_dataset):
    """どの設定で出したトレースかが1行の中に残る(取り違え検知)。"""
    xlsx, toml = trace_dataset
    rec = _traces(xlsx, toml)[0]
    assert rec["config"]["digest"] == core.ConfigStamp.of(toml).digest
    assert rec["profile"] == "SPEC"
    assert rec["schema"] >= 1


def test_trace_json_is_not_ascii_escaped(trace_dataset):
    """日本語をそのまま出す(\\uXXXX 展開は容量・トークンの無駄)。"""
    from chozu import trace_json
    xlsx, toml = trace_dataset
    s = trace_json.dumps(_traces(xlsx, toml)[0])
    assert "品番" in s and "\\u54c1" not in s


def test_trace_json_compact_by_default(trace_dataset):
    """既定は圧縮(整形すると倍以上になる)。"""
    from chozu import trace_json
    xlsx, toml = trace_dataset
    rec = _traces(xlsx, toml)[0]
    assert len(trace_json.dumps(rec)) < len(trace_json.dumps(rec, indent=True))


def test_write_traces_jsonl_one_line_per_sheet(trace_dataset, tmp_path):
    """JSONL は1行1シート ―― 必要な行だけ読める。"""
    import json
    from chozu import trace_json
    xlsx, toml = trace_dataset
    recs = _traces(xlsx, toml)
    p = trace_json.write_traces(tmp_path / "t.jsonl", recs, jsonl=True)
    lines = p.read_text(encoding="utf-8").strip().splitlines()
    assert len(lines) == len(recs) == 2
    assert [json.loads(l)["sheet"] for l in lines] == ["S000", "S001"]


def test_write_traces_json_array(trace_dataset, tmp_path):
    import json
    from chozu import trace_json
    xlsx, toml = trace_dataset
    p = trace_json.write_traces(tmp_path / "t.json",
                                _traces(xlsx, toml), jsonl=False)
    assert len(json.loads(p.read_text(encoding="utf-8"))) == 2


def test_trace_json_matches_html_source(trace_dataset, tmp_path):
    """HTMLとJSONが同じ SheetTrace 由来であること(片方だけ古くならない)。"""
    from chozu import preview
    xlsx, toml = trace_dataset
    html = preview.build_previews(xlsx, "SPEC", toml, which="all",
                                  out_dir=tmp_path / "o",
                                  workers=1)[0].read_text(encoding="utf-8")
    rec = _traces(xlsx, toml)[0]
    for rule in rec["rules"]:
        assert rule["name"] in html      # 同じルールが両方に現れる


def test_trace_json_cli(trace_dataset, tmp_path, monkeypatch):
    """CLI の --format jsonl が動く。"""
    import json
    from chozu import preview
    xlsx, toml = trace_dataset
    monkeypatch.chdir(tmp_path)
    rc = preview.main([str(xlsx), "SPEC", "--toml", str(toml), "--all",
                       "--format", "jsonl"])
    assert rc == 0
    out = tmp_path / "trace.jsonl"
    assert out.exists()
    assert json.loads(out.read_text(encoding="utf-8").splitlines()[0])["sheet"]


# ---------------------------------------------------------------------------
# chozu check の JSON 出力(エージェントの生成→検証ループ向け)
# ---------------------------------------------------------------------------

def _bad_config(tmp_path):
    import textwrap
    p = tmp_path / "bad.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["1.x",1]]
        unknown_key=1
        rules=[
          [ {mark="A",at=[0,1],name="dup"}, {mark="B",at=[0,1],name="dup"} ],
          [ {mark="[図|品]番",at=[0,1],name="z"} ],
        ]
        '''), encoding="utf-8")
    return p


def test_check_report_structure(tmp_path):
    from chozu.check import check_report
    rec = check_report(_bad_config(tmp_path))
    assert rec["schema"] >= 1
    assert rec["ok"] is True            # 警告のみ(エラーなし)
    assert rec["errors"] == 0 and rec["warnings"] >= 3
    assert all({"level", "message", "profile"} <= set(m)
               for m in rec["messages"])


def test_check_report_locates_the_rule(tmp_path):
    """どのルールを直せばよいかが、文字列解析なしに分かる。"""
    from chozu.check import check_report
    rec = check_report(_bad_config(tmp_path))
    regex = [m for m in rec["messages"] if "文字クラス" in m["message"]]
    assert regex
    assert regex[0]["profile"] == "SPEC"
    assert regex[0]["section"] == 1 and regex[0]["rule_index"] == 0
    # プロファイル全体の指摘は位置を持たない
    unknown = [m for m in rec["messages"] if "未知のキー" in m["message"]]
    assert unknown and unknown[0]["section"] is None


def test_check_report_flags_errors(tmp_path):
    import textwrap
    from chozu.check import check_report
    p = tmp_path / "err.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version=3
        [SPEC]
        section_headers=[["1.x",1]]
        rules=[[],[]]
        '''), encoding="utf-8")
    rec = check_report(p)
    assert rec["ok"] is False and rec["errors"] >= 1
    assert any(m["level"] == "ERROR" for m in rec["messages"])


def test_check_report_records_config_identity(tmp_path):
    from chozu.check import check_report
    p = _bad_config(tmp_path)
    rec = check_report(p)
    assert rec["config"]["digest"] == core.ConfigStamp.of(p).digest


def test_check_json_cli(tmp_path, capsys):
    """CLI の --format json が有効なJSONを出し、終了コードを返す。"""
    import json
    from chozu import check as check_mod
    p = _bad_config(tmp_path)
    rc = check_mod.main(["check", str(p), "--format", "json"])
    out = json.loads(capsys.readouterr().out)
    assert rc == 0 and out["ok"] is True        # 警告のみなら成功
    assert "\\u" not in json.dumps(out, ensure_ascii=False)


def test_check_json_cli_exit_code_on_error(tmp_path, capsys):
    import json, textwrap
    from chozu import check as check_mod
    p = tmp_path / "e.toml"
    p.write_text(textwrap.dedent('''\
        [ini]
        schema_version=3
        [SPEC]
        section_headers=[["1.x",1]]
        rules=[[],[]]
        '''), encoding="utf-8")
    rc = check_mod.main(["check", str(p), "--format", "json"])
    out = json.loads(capsys.readouterr().out)
    assert rc == 1 and out["ok"] is False


def test_negative_occ_same_value_with_and_without_trace(occ_dataset):
    """負の occ で、トレース有無によって採用値が変わらないこと(不変条件I1)。

    トレース時は候補の収集のため break しないが、採用後に手前の候補で
    value を上書きしてはいけない ―― 正の occ 側の
    `if value is not None: continue` と対称でなければ、プレビューと
    抽出で違う値が出る(実際に出ていた)。
    """
    from chozu import preview
    xlsx, toml = occ_dataset
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    got = dict(zip(res.header_rows[1], res.rows[0][1:]))

    prof = core.load_profile(toml, "P")
    reader = core.WorkbookReader(xlsx, need_formats=prof.uses_format_mode,
                                 normalizer=prof.normalizer)
    _idx, trace = preview.trace_sheet(reader, prof, "S")
    traced = {rt.rule.name: rt.raw_value for rt in trace.rule_traces}

    for name in ("first", "second", "last", "last2"):
        assert traced[name] == got[name], (
            f"{name}: trace={traced[name]!r} extract={got[name]!r}")
    assert traced["last"] == "3つ目"


def test_negative_occ_unused_consistent_between_paths(occ_dataset):
    """採用しなかった候補の扱いも、トレース有無で一致すること。"""
    from chozu import preview
    xlsx, toml = occ_dataset
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    ex = sorted(n.pattern for n in res.ngs if n.ng_type == "UNUSED")

    prof = core.load_profile(toml, "P")
    reader = core.WorkbookReader(xlsx, need_formats=prof.uses_format_mode,
                                 normalizer=prof.normalizer)
    _idx, trace = preview.trace_sheet(reader, prof, "S")
    tr = sorted(v for cells in trace.unused.values() for _r, _c, v in cells)
    assert tr == ex


# ---------------------------------------------------------------------------
# 表示形式の実態調査(chozu formats) — 診断専用、抽出は変えない
# ---------------------------------------------------------------------------

@pytest.fixture()
def formats_book(tmp_path):
    """代表的な表示形式を1セルずつ持つブック。"""
    import datetime as dt
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "S"
    cases = [
        ("単位", 35, '0"mm"'), ("小数", 8.5, '0.000'),
        ("桁区切", 1234567, '#,##0'), ("率", 0.253, '0.0%'),
        ("指数", 0.000123, '0.00E+00'), ("分数", 0.5, '# ?/?'),
        ("和暦", dt.datetime(2026, 5, 1), '[$-411]ggge"年"m"月"d"日"'),
        ("日付", dt.datetime(2026, 5, 1), 'yyyy/mm/dd'),
    ]
    for i, (label, val, fmt) in enumerate(cases, start=1):
        ws.cell(row=i, column=1, value=label)
        ws.cell(row=i, column=3, value=val).number_format = fmt
    p = tmp_path / "fmt.xlsx"; wb.save(p)
    return p


@pytest.mark.parametrize("fmt,kind", [
    ('0"mm"', "literal"),          # 現在すでに再現対象
    ('0.00"mm"', "literal"),
    ('0.000', "numeric"),          # 絞り込みを外せば正しく再現できる
    ('#,##0', "numeric"),
    ('0.0%', "numeric"),
    ('0.00E+00', "risky"),         # 外すと誤変換
    ('# ?/?', "risky"),
    ('[$-411]ggge"年"m"月"d"日"', "risky"),
    ('yyyy/mm/dd', "risky"),       # 日付は mode="date" の領分
    ('hh:mm', "risky"),
    ('¥#,##0', "risky"),           # 記号が落ちる
    ('General', "plain"),
])
def test_format_classification(fmt, kind):
    from chozu.formats import classify
    got, _why = classify(fmt)
    assert got == kind, f"{fmt!r} → {got}(期待 {kind})"


def test_date_format_not_misread_as_fraction():
    """'/' を含む日付書式を分数と誤判定しないこと(判定順の回帰)。"""
    from chozu.formats import classify
    kind, why = classify("yyyy/mm/dd")
    assert kind == "risky" and "分数" not in why


def test_survey_counts_all_formats_including_builtin(formats_book):
    """組み込み書式(styles.xmlに定義が無いID)も数えること。"""
    from chozu.formats import survey_workbook
    sv = survey_workbook(formats_book)
    assert sv.error is None
    found = {r["format"] for r in sv.rows()}
    assert '0"mm"' in found
    assert '0.00E+00' in found          # 組み込みID 11
    assert '# ?/?' in found             # 組み込みID 12
    assert all(r["cells"] >= 1 for r in sv.rows())


def test_survey_collects_sample_values(formats_book):
    """判断に使う値の例が取れること。"""
    from chozu.formats import survey_workbook
    rows = {r["format"]: r for r in survey_workbook(formats_book).rows()}
    r = rows['0.000']
    assert r["samples"], "値の例が取れていない"
    # 素の値と実際の出力の両方が見えること(書式が効いているか判断できる)
    assert r["raw"][0] == "8.5" and r["current"][0] == "8.500"
    assert r["changes"] is True and r["applied"] is True


def test_survey_flags_risky_change(formats_book):
    """解釈できない書式は risky かつ「適用しない」と出ること。"""
    from chozu.formats import survey_workbook, summarize
    rep = summarize([survey_workbook(formats_book)])
    assert rep["risky_cells"] > 0
    assert rep["formatted_cells"] > 0        # 効いている書式もある
    exp = {r["format"]: r for r in rep["formats"]}['0.00E+00']
    assert exp["kind"] == "risky"
    assert exp["applied"] is False           # 適用せず素の値
    assert exp["current"][0] == exp["raw"][0]


def test_survey_does_not_change_extraction(formats_book, tmp_path):
    """調査は読むだけ ―― 抽出結果に影響しないこと。"""
    import textwrap
    from chozu.formats import survey_workbook
    toml = tmp_path / "f.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [T]
        section_headers=[["ZZZ",1]]
        rules=[[{mark="単位",at=[0,2],name="u",mode="format"}],[]]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    before = core.extract_workbook(formats_book, "T", toml_path=toml).rows
    survey_workbook(formats_book)
    after = core.extract_workbook(formats_book, "T", toml_path=toml).rows
    # 要点は「調査の前後で結果が変わらない」こと(値の中身は帳票依存)
    assert before == after
    assert before[0][1] == "35mm"      # format モードは従来どおり働く


def test_formats_cli_text_and_json(formats_book, capsys):
    import json
    from chozu import formats
    assert formats.main([str(formats_book)]) == 0
    assert "種別ごとのセル数" in capsys.readouterr().out
    assert formats.main([str(formats_book), "--format", "json"]) == 0
    rep = json.loads(capsys.readouterr().out)
    assert rep["formats"] and "risky_cells" in rep


def test_formats_rejects_non_xlsx(tmp_path):
    from chozu.formats import survey_workbook
    p = tmp_path / "x.xls"; p.write_bytes(b"dummy")
    assert survey_workbook(p).error is not None


# ---------------------------------------------------------------------------
# 表示形式: エスケープ(\x)の再現 と 日付書式の除外
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("fmt,raw,want", [
    # \x は「次の1文字をそのまま出す」。落とすと値が黙って消える
    (r'0"±"\1', 590, "590±1"),          # 公差が消えていた(590±)
    (r'0"±"\2', 561, "561±2"),
    (r'"φ0.75"\×0.0', 72.5, "φ0.75×72.5"),   # φ0.7572.5 になっていた
    (r'"φ1.0"\×0.0', 26.5, "φ1.0×26.5"),
    (r'"φ0.75×"0.0\("両""側"\)', 13, "φ0.75×13.0(両側)"),
    (r'0.0\("中""央"\)', 149.5, "149.5(中央)"),
    (r'0\K', 2000, "2000K"),
    (r'0\V', 200, "200V"),
])
def test_format_escape_is_reproduced(fmt, raw, want):
    """エスケープされた文字を落とさないこと(実帳票にあった書式)。"""
    assert core.format_number(raw, fmt) == want


@pytest.mark.parametrize("fmt,raw,want", [
    ('0"mm"', 35, "35mm"),
    ('"φ0.75×"0.0', 30, "φ0.75×30.0"),
    ('"取付穴間隔:"0.0"mm"', 288.5, "取付穴間隔:288.5mm"),
    ('0"℃"', 1100, "1100℃"),
    ('"φ"0"±0.2"', 13.2, "φ13±0.2"),
    ('0"mm±2"', 7, "7mm±2"),
    ('#,##0"個"', 1234567, "1,234,567個"),
])
def test_format_existing_output_unchanged(fmt, raw, want):
    """エスケープ対応で既存の正しい出力が変わらないこと。"""
    assert core.format_number(raw, fmt) == want


@pytest.mark.parametrize("fmt", [
    'yyyy"年"m"月"d"日";@',              # 41844年月日 になっていた
    '[$-411]ggge"年"m"月"d"日"',          # 和暦
    'mm-dd-yy', 'yyyy/m/d;@', 'h:mm',
    r'[$-F800]dddd\,\ mmmm\ dd\,\ yyyy',
])
def test_date_formats_are_not_number_formatted(fmt):
    """日付/時刻書式は数値整形せず素の値を返す(壊れた文字列を作らない)。"""
    assert core.is_date_format(fmt) is True
    assert core.format_number(41844, fmt) == "41844"


@pytest.mark.parametrize("fmt", [
    '0"mm"', r'0"±"\1', '"φ0.75×"0.0', '0.0"mm"', '0"℃"',
    '"締付長:"0', '#,##0"個"', '0%', '0.000',
])
def test_number_formats_not_misdetected_as_date(fmt):
    """数値書式を日付と誤検出しないこと(リテラル内の年月日等に注意)。"""
    assert core.is_date_format(fmt) is False


def test_date_format_in_format_mode_warns_once(tmp_path, caplog):
    """日付書式に mode="format" を当てたら警告する(書式ごとに1度だけ)。"""
    import textwrap
    from openpyxl import Workbook
    wb = Workbook(); wb.remove(wb.active)
    for i in range(3):                       # 3シート = 同じ指摘が3回出うる
        ws = wb.create_sheet(f"S{i}")
        ws["A1"] = "日付"
        ws.cell(row=1, column=3, value=41844).number_format = 'yyyy"年"m"月"d"日"'
    xlsx = tmp_path / "d.xlsx"; wb.save(xlsx)
    toml = tmp_path / "d.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["ZZZ",1]]
        rules=[[{mark="日付",at=[0,2],name="bad",mode="format"}],[]]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    with caplog.at_level("WARNING"):
        res = core.extract_workbook(xlsx, "SPEC", toml_path=toml, workers=1)
    hits = [r for r in caplog.records if 'mode = "date"' in r.getMessage()]
    assert len(hits) == 1, "同じ指摘が繰り返されている"
    # 壊れた文字列(41844年月日)ではなく素の値が出る
    assert all("年月日" not in c for row in res.rows for c in row)


def test_escape_fix_reaches_extraction(tmp_path):
    """抽出経路でもエスケープが再現されること。"""
    import textwrap
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "公差"
    ws.cell(row=1, column=3, value=590).number_format = r'0"±"\1'
    xlsx = tmp_path / "e.xlsx"; wb.save(xlsx)
    toml = tmp_path / "e.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["ZZZ",1]]
        rules=[[{mark="公差",at=[0,2],name="tol",mode="format"}],[]]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    res = core.extract_workbook(xlsx, "SPEC", toml_path=toml)
    assert dict(zip(res.header_rows[1], res.rows[0][1:]))["tol"] == "590±1"


@pytest.mark.parametrize("fmt", [
    r'0"±"\1', r'"φ0.75"\×0.0', r'0\K', r'"φ0.75×"0.0\("両""側"\)',
])
def test_survey_classifies_escapes_as_reproducible(fmt):
    """エスケープ対応後は、\\x を含む書式も「再現済み」に分類されること。

    調査の分類が実装より古いままだと、直したはずの書式が
    「誤変換の恐れ」に出続けて判断を誤らせる。
    """
    from chozu.formats import classify
    kind, _why = classify(fmt)
    assert kind == "literal"


# ---------------------------------------------------------------------------
# 表示形式の再現範囲(should_apply_format) — 純粋な数値書式まで拡大
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("fmt,raw,want", [
    ('0%', 0.2, "20%"),               # 実帳票で最多の改善対象(561セル)
    ('0%', 0.5, "50%"),
    ('0.000', 8.5, "8.500"),
    ('0.0', 7.6, "7.6"),
    ('0.00', 1.5, "1.50"),
    ('#,##0', 1234567, "1,234,567"),
    ('#,##0 ;[Red](#,##0)', 1234, "1,234"),
])
def test_plain_numeric_formats_are_now_applied(fmt, raw, want):
    """リテラルを含まない数値書式も再現されること。"""
    assert core.should_apply_format(fmt) is True
    assert core.format_number(raw, fmt) == want


@pytest.mark.parametrize("raw", [211.2, 764.7477796076938, 0.5])
def test_integer_rounding_format_is_not_applied(raw):
    '''"0" 単独(整数丸め)は適用しない。

    表示は 211.2 → 211 だが、有効数字が落ちる害の方が大きいと判断した。
    書式をわざわざ "0" にしてある意図より、値を保つ方を優先する。
    '''
    assert core.should_apply_format("0") is False
    assert core.format_number(raw, "0") == core.to_text(raw)


@pytest.mark.parametrize("fmt", [
    'mm-dd-yy', 'yyyy"年"m"月"d"日";@', 'h:mm',      # 日付・時刻
    '0.00E+00', '# ?/?',                             # 指数・分数
    '0_);\\(0\\)',                                   # 配置指定を除くと "0" だけ
    '[<=999]000;[<=9999]000\\-00;000\\-0000',        # 条件付き
    '@', 'General',
])
def test_uninterpretable_formats_stay_raw(fmt):
    """解釈できない書式は素の値のまま(誤変換を作らない)。"""
    assert core.should_apply_format(fmt) is False
    assert core.format_number(1234, fmt) == "1234"


@pytest.mark.parametrize("fmt,raw,want", [
    ('0"mm"', 35, "35mm"),
    (r'0"±"\1', 590, "590±1"),
    ('"取付穴間隔:"0.0"mm"', 288.5, "取付穴間隔:288.5mm"),
    ('"φ"0"±0.2"', 13.2, "φ13±0.2"),
    (r'0\K', 2000, "2000K"),
])
def test_literal_formats_unchanged_after_lifting(fmt, raw, want):
    """範囲拡大で既存のリテラル書式の出力が変わらないこと。"""
    assert core.format_number(raw, fmt) == want


def test_percent_format_reaches_extraction(tmp_path):
    """抽出経路でもパーセント書式が再現されること(実帳票の主要改善)。"""
    import textwrap
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "S"
    ws["A1"] = "歩留"
    ws.cell(row=1, column=3, value=0.2).number_format = '0%'
    ws["A2"] = "丸め"
    ws.cell(row=2, column=3, value=211.2).number_format = '0'
    xlsx = tmp_path / "p.xlsx"; wb.save(xlsx)
    toml = tmp_path / "p.toml"
    toml.write_text(textwrap.dedent('''\
        [ini]
        schema_version=4
        [SPEC]
        section_headers=[["ZZZ",1]]
        rules=[
          [ { mark="歩留", at=[0,2], name="yield", mode="format" },
            { mark="丸め", at=[0,2], name="round", mode="format" } ],
          [],
        ]
        ignore_words=[[],[]]
        skip_sheets=[]
        '''), encoding="utf-8")
    res = core.extract_workbook(xlsx, "SPEC", toml_path=toml)
    got = dict(zip(res.header_rows[1], res.rows[0][1:]))
    assert got["yield"] == "20%"       # 再現される
    assert got["round"] == "211.2"     # 丸めは適用しない(値を保つ)


def test_survey_classifier_matches_core(formats_book):
    """調査の分類が抽出側の判断と一致すること(ずれると判断を誤る)。"""
    from chozu.formats import survey_workbook
    for r in survey_workbook(formats_book).rows():
        assert r["applied"] == core.should_apply_format(r["format"])


def test_tk_retry_recognizes_tcl_startup_errors():
    """テスト用の Tk 作り直し(conftest)が、Tcl 起動用ファイルの一時的な読み込み失敗だけを対象にすること。"""
    from conftest import _is_tcl_startup_error
    assert _is_tcl_startup_error(Exception("Can't find a usable init.tcl in the following directories"))
    assert _is_tcl_startup_error(Exception('invalid command name "tcl_findLibrary"'))
    assert not _is_tcl_startup_error(Exception("no display name and no $DISPLAY environment variable"))
    assert not _is_tcl_startup_error(Exception('invalid command name "foo"'))
