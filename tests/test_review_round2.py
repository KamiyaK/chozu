# -*- coding: utf-8 -*-
"""コードレビュー(2巡目)で見つかった不具合・改善の回帰テスト。

合成ブックだけを使い、実データ・社内固有の語は含めない。
"""

import json
import logging
import os
import re
import subprocess
import sys
import textwrap

import pytest

openpyxl = pytest.importorskip("openpyxl")

from chozu import check, core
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


def _row(res):
    return dict(zip(core._csv_header(res.header_rows), res.rows[0]))


# ---------------------------------------------------------------------------
# A1: 目印の前方一致による取り違えを check が警告する
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("pattern, want", [
    ("外径", "外径"),
    ("外径$", "外径"),
    ("品\\s*番", "品番"),
    ("幅\\(mm\\)", "幅(mm)"),
    ("図番|品番", None),          # 選択: 当たる文字列が1つに決まらない
    ("外径.*", None),
    ("[内外]径", None),
    ("\\d+号", None),
    ("", None),
])
def test_literal_of(pattern, want):
    assert check.literal_of(pattern) == want


def _shadow_toml(od_mark):
    return f'''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ {{ mark = "品番", at = [0, 1], name = "pn" }} ],
          [ {{ mark = '{od_mark}', at = [0, 1], name = "od" }},
            {{ mark = "外径公差", at = [0, 1], name = "od_tol" }} ],
        ]
        '''


def _shadow_book(wb):
    ws = wb.active
    ws["A1"] = "品番"; ws["B1"] = "X1"
    ws["A3"] = "1.部品"
    ws["A4"] = "外径公差"; ws["B4"] = "±0.2"     # 公差の行が先に現れる
    ws["A5"] = "外径"; ws["B5"] = 10


def test_check_warns_on_prefix_shadowing(tmp_path):
    xlsx, toml = _write(tmp_path, _shadow_toml("外径"), _shadow_book)
    # 実際に取り違えが起きる設定であること(外径に公差の値が入る)
    assert _row(core.extract_workbook(xlsx, "P", toml_path=toml))["od"] == "±0.2"
    warns = [(w, t) for lv, w, t in check_messages(toml) if lv == "WARN"]
    assert len(warns) == 1
    where, text = warns[0]
    assert where == "[P] rules[1][0]"
    assert "外径公差" in text and "'外径$'" in text


def test_suggested_fix_removes_warning_and_mistake(tmp_path):
    xlsx, toml = _write(tmp_path, _shadow_toml("外径$"), _shadow_book)
    assert check_messages(toml) == []
    got = _row(core.extract_workbook(xlsx, "P", toml_path=toml))
    assert (got["od"], got["od_tol"]) == ("10", "±0.2")


def test_no_shadow_warning_for_same_mark_with_occ(tmp_path):
    """同じ目印を occ で取り分けるのは正当な書き方。警告しない。"""
    _xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "形式", at = [0, 1], name = "f1" },
            { mark = "形式", at = [0, 1], name = "f2", occ = 2 },
            { mark = "形\\\\s*式", at = [0, 1], name = "f3", occ = 3 } ],
        ]
        ''', _shadow_book)
    assert [t for lv, _w, t in check_messages(toml) if "前方一致" in t] == []


# ---------------------------------------------------------------------------
# A3: 並列実行でも、抽出中の警告が親のログに届く
# ---------------------------------------------------------------------------

class _Catch(logging.Handler):
    def __init__(self):
        super().__init__()
        self.messages = []

    def emit(self, record):
        self.messages.append((record.levelno, record.getMessage()))


def _date_format_book(n_sheets):
    def build(wb):
        wb.remove(wb.active)
        for i in range(n_sheets):
            ws = wb.create_sheet(f"S{i:03d}")
            ws["A1"] = "発行"
            ws.cell(1, 2, 46241).number_format = 'yyyy"年"m"月"d"日"'
    return build


_DATE_TOML = '''
    [ini]
    schema_version = 4
    [P]
    section_headers = [["ZZZ", 1]]
    rules = [
      [ { mark = "発行", at = [0, 1], name = "dt", mode = "format" } ],
      [],
    ]
    '''


@pytest.mark.parametrize("workers", [1, 2])
def test_extraction_warnings_reach_parent_logger(tmp_path, workers):
    """以前は並列(workers>=2)のときだけ、警告が0件になっていた。"""
    xlsx, toml = _write(tmp_path, _DATE_TOML, _date_format_book(80))
    core._warned_date_formats.clear()
    catch = _Catch()
    log = logging.getLogger("chozu")
    log.addHandler(catch)
    try:
        res = core.extract_workbook(xlsx, "P", toml_path=toml, workers=workers)
    finally:
        log.removeHandler(catch)
    assert len(res.rows) == 80
    warns = [m for lv, m in catch.messages
             if lv >= logging.WARNING and 'mode="format"' in m]
    # ワーカーが複数でも、同じ警告は1回だけ出る
    assert len(warns) == 1, catch.messages


# ---------------------------------------------------------------------------
# A4 / C3: chozu init の雛形
# ---------------------------------------------------------------------------

def _draft(tmp_path, xlsx, sheet="Sheet", annotated=None):
    """雛形を生成し、(TOML文字列, それで抽出した1行) を返す。"""
    from chozu import scaffold
    reader = core.WorkbookReader(xlsx, need_formats=False)
    index = reader.sheet_index(sheet)
    if annotated is None:
        sections, rules = scaffold.infer_plain(index)
    else:
        sections, rules = scaffold.infer_annotated(annotated, sheet, index)
    text = scaffold.emit_toml("NEW", sections, rules)
    out = tmp_path / "draft.toml"
    out.write_text(text, encoding="utf-8")
    res = core.extract_workbook(xlsx, "NEW", toml_path=out)
    return text, _row(res), rules


def test_scaffold_numbers_repeated_labels(tmp_path):
    """同じラベルが2つあると、以前は2つ目も1つ目の値(5)を取っていた。"""
    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A3"] = "1.部品"
        ws["A4"] = "幅"; ws["B4"] = 5
        ws["A5"] = "幅"; ws["B5"] = 7
        ws["A6"] = "2.検査"
        ws["A7"] = "幅"; ws["B7"] = 9          # 別セクションは1から数え直す
    xlsx, _ = _write(tmp_path, "", build)
    text, got, rules = _draft(tmp_path, xlsx)
    assert [r.occurrence for r in rules if r.label_text == "幅"] == [1, 2, 1]
    assert text.count("occ = 2") == 1 and "occ = 1" not in text
    assert [got[r.name] for r in rules] == ["X1", "5", "7", "9"]


def test_scaffold_occurrence_counts_prefix_matches(tmp_path):
    """目印は前方一致なので、「幅(内)」も「幅」の候補に数えられる。
    雛形の occ は抽出エンジンと同じ数え方でなければならない。"""
    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A3"] = "1.部品"
        ws["A4"] = "幅(内)"; ws["B4"] = 3
        ws["A5"] = "幅"; ws["B5"] = 5
    xlsx, _ = _write(tmp_path, "", build)
    _text, got, rules = _draft(tmp_path, xlsx)
    assert [(r.label_text, r.occurrence) for r in rules] \
        == [("品番", 1), ("幅(内)", 1), ("幅", 2)]
    assert [got[r.name] for r in rules] == ["X1", "3", "5"]


def _teacher(tmp_path, build):
    wb = openpyxl.Workbook()
    build(wb)
    path = tmp_path / "teacher.xlsx"
    wb.save(path)
    return path


def test_scaffold_accepts_japanese_tags(tmp_path, caplog):
    from openpyxl.comments import Comment

    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A1"].comment = Comment("@品番:L", "t")
        ws["B1"].comment = Comment("＠品番：V", "t")     # 全角の ＠ ：
        ws["A3"] = "1.部品"
        ws["A4"] = "外径"; ws["B4"] = 10
        ws["A4"].comment = Comment("@外径", "t")
        ws["B4"].comment = Comment("@外径", "t")
    teacher = _teacher(tmp_path, build)
    with caplog.at_level(logging.WARNING, logger="chozu"):
        text, got, rules = _draft(tmp_path, teacher, annotated=teacher)
    assert sorted(r.name for r in rules) == ["品番", "外径"]
    assert (got["品番"], got["外径"]) == ("X1", "10")
    assert 'name = "品番"' in text
    assert caplog.records == []


def test_scaffold_warns_on_unreadable_and_extra_tags(tmp_path, caplog):
    from openpyxl.comments import Comment

    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"; ws["C1"] = "予備"
        for ref in ("A1", "B1", "C1"):
            ws[ref].comment = Comment("@pn", "t")       # 3つに付いている
        ws["A2"] = "備考"
        ws["A2"].comment = Comment("@ ここは後で確認", "t")   # タグではない
    teacher = _teacher(tmp_path, build)
    with caplog.at_level(logging.WARNING, logger="chozu"):
        _text, got, _rules = _draft(tmp_path, teacher, annotated=teacher)
    assert got["pn"] == "X1"
    messages = [r.getMessage() for r in caplog.records]
    assert any("@pn" in m and "3個" in m for m in messages)
    assert any("タグとして" in m and "(2,1)" in m for m in messages)


def test_scaffold_teacher_reads_first_sheet_not_active(tmp_path):
    """シート名を省略したとき、教師ブックの「開いていたシート」ではなく
    元のブックと同じ先頭シートを読むこと。"""
    from openpyxl.comments import Comment
    from chozu import scaffold

    def build(wb):
        ws = wb.active
        ws.title = "FORM"
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A1"].comment = Comment("@pn", "t")
        ws["B1"].comment = Comment("@pn", "t")
        other = wb.create_sheet("MEMO")
        other["A1"] = "無関係"
        wb.active = 1                          # MEMO を開いた状態で保存
    teacher = _teacher(tmp_path, build)
    out = tmp_path / "draft.toml"
    assert scaffold.main([str(teacher), "--annotated", str(teacher),
                          "-o", str(out)]) == 0
    assert 'name = "pn"' in out.read_text(encoding="utf-8")


def test_scaffold_without_sections_is_loadable(tmp_path):
    """見出しの無い帳票の雛形は、以前は読み込めなかった
    (section_headers が空になり、エラーで落ちていた)。"""
    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A2"] = "幅"; ws["B2"] = 5
    xlsx, _ = _write(tmp_path, "", build)
    text, got, rules = _draft(tmp_path, xlsx)
    assert [got[r.name] for r in rules] == ["X1", "5"]
    assert check_messages(tmp_path / "draft.toml") == []
    assert "検出できません" in text


# ---------------------------------------------------------------------------
# A5: JSON出力は、出力先の文字コードに依らず UTF-8
# ---------------------------------------------------------------------------

def _run_cli(args, encoding, cwd):
    """標準出力の文字コードを指定して CLI を実行し、出力のバイト列を返す。

    PYTHONIOENCODING=cp932 は、日本語Windowsでパイプやファイルへ流したときの
    状態(ロケールの文字コードが使われる)を再現する。
    """
    env = dict(os.environ, PYTHONIOENCODING=encoding)
    proc = subprocess.run([sys.executable, "-m", "chozu.cli", *args],
                          env=env, cwd=cwd, capture_output=True)
    return proc.returncode, proc.stdout, proc.stderr


@pytest.mark.parametrize("encoding", ["cp932", "utf-8", "ascii"])
def test_check_json_is_utf8_regardless_of_stdout_encoding(tmp_path, encoding):
    toml = tmp_path / "c.toml"
    # ⌀(U+2300)は cp932 に無い文字。以前は出力の途中で落ちていた。
    toml.write_text(textwrap.dedent('''
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [ [ { mark = "⌀径|[幅|長]", at = [0, 1], name = "d" } ], [] ]
        '''), encoding="utf-8")
    code, out, err = _run_cli(["check", "c.toml", "--format", "json"],
                              encoding, tmp_path)
    assert code == 0, err.decode("utf-8", "replace")
    rec = json.loads(out.decode("utf-8"))
    assert rec["warnings"] == 1
    assert "文字クラス [幅|長]" in rec["messages"][0]["message"]


def test_formats_json_is_utf8_regardless_of_stdout_encoding(tmp_path):
    def build(wb):
        ws = wb.active
        ws["A1"] = "外径"
        ws.cell(1, 2, 10.25).number_format = '"⌀"0.0"㎜"'
    _write(tmp_path, "", build)
    code, out, err = _run_cli(["formats", "b.xlsx", "--format", "json"],
                              "cp932", tmp_path)
    assert code == 0, err.decode("utf-8", "replace")
    rec = json.loads(out.decode("utf-8"))
    assert rec["formats"][0]["format"] == '"⌀"0.0"㎜"'
    assert rec["formats"][0]["current"] == ["⌀10.3㎜"]


# ---------------------------------------------------------------------------
# B1: name・目印が同じルールが、集計で1行に合算されない
# ---------------------------------------------------------------------------

_SAME_NAME_TOML = '''
    [ini]
    schema_version = 4
    [P]
    section_headers = [["1.部品", 1]]
    rules = [
      [ { mark = "品番", at = [0, 1], name = "pn" } ],
      [ { mark = "形式", at = [0, 1], name = "fmt", occ = 1 },
        { mark = "形式", at = [0, 1], name = "fmt", occ = 2 },
        { mark = "形式", at = [0, 1], name = "fmt", occ = 3, required = false } ],
    ]
    '''


def _same_name_book(n_sheets=1):
    def build(wb):
        wb.remove(wb.active)
        for i in range(n_sheets):
            ws = wb.create_sheet(f"S{i:03d}")
            ws["A1"] = "品番"; ws["B1"] = "X1"
            ws["A3"] = "1.部品"
            ws["A4"] = "形式"; ws["B4"] = "A型"
            ws["A5"] = "形式"; ws["B5"] = "B型"
    return build


def test_stats_keep_same_name_rules_apart(tmp_path):
    """以前は3ルールが1行になり、1シートなのに「3シート」と数えられた。"""
    xlsx, toml = _write(tmp_path, _SAME_NAME_TOML, _same_name_book())
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    rows = [(r.display_name, r.sheets, r.filled, dict(r.values))
            for r in res.stats.rule_list()]
    assert rows == [
        ("pn", 1, 1, {"X1": 1}),
        ("fmt", 1, 1, {"A型": 1}),
        ("fmt #2", 1, 1, {"B型": 1}),
        ("fmt #3", 1, 0, {}),
    ]
    # 3つ目(任意・値なし)が、他の2つの成績に紛れない
    third = res.stats.rule_list()[3]
    assert third.fill_rate() == 0.0 and third.hit_rate() == 1.0


def test_stats_same_name_rules_merge_identically_in_parallel(tmp_path):
    xlsx, toml = _write(tmp_path, _SAME_NAME_TOML, _same_name_book(80))
    seq = core.extract_workbook(xlsx, "P", toml_path=toml, workers=1).stats
    par = core.extract_workbook(xlsx, "P", toml_path=toml, workers=2).stats
    def view(st):
        return [(r.display_name, r.sheets, r.hits, r.filled, dict(r.values))
                for r in st.rule_list()]
    assert view(seq) == view(par)
    assert [r.sheets for r in seq.rule_list()] == [80, 80, 80, 80]


# ---------------------------------------------------------------------------
# B2: 救済されたセクションが、隣の見出し行の帯色を塗り替えない
# ---------------------------------------------------------------------------

def test_preview_band_colour_ignores_rescued_section(tmp_path):
    from chozu import preview

    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A3"] = "1.部品"
        ws["A4"] = "幅"; ws["B4"] = 5
        ws["A6"] = "2.検査(改)"                 # 見出しが取れない
        ws["A7"] = "試験時間"; ws["B7"] = 30
    xlsx, toml = _write(tmp_path, '''
        [ini]
        schema_version = 4
        [P]
        scan_missing_sections = true
        section_headers = [["1.部品", 1], ["2.検査", 2]]
        rules = [
          [ { mark = "品番", at = [0, 1], name = "pn" } ],
          [ { mark = "幅", at = [0, 1], name = "w" } ],
          [ { mark = "試験時間", at = [0, 1], name = "t" } ],
        ]
        ''', build)
    prof = core.load_profile(toml, "P")
    reader = core.WorkbookReader(xlsx, need_formats=False,
                                 normalizer=prof.normalizer)
    index, trace = preview.trace_sheet(reader, prof, "Sheet")
    assert trace.rescued == frozenset({2})
    html = preview.render_preview(index, trace, prof)
    bands = dict(re.findall(
        r'<tr class="bd"><th style="background:(#\w+)">(\d+)</th>', html))
    # 見出し行(3行目)は、セクション1の色。以前はセクション2の色だった。
    assert bands == {preview.SECTION_COLORS[0]: "1",
                     preview.SECTION_COLORS[1]: "3"}


# ---------------------------------------------------------------------------
# B3: chozu formats の種別表示が、実際の適用判定と食い違わない
# ---------------------------------------------------------------------------

_FORMAT_SAMPLES = [
    '0"mm"', '0.0"mm"_ ', '[$-411]0"個"', '[Red]0"mm"', '"個"', '0.00', '0',
    '#,##0', '#,##0,"千円"', '0%', '0.0%', 'General', '@',
    '_ * #,##0_ ;_ * -#,##0_ ', '0.00E+00', '0.00E+00"N"', '# ?/?',
    '# ?/?"インチ"', 'yyyy"年"m"月"d"日"', '[$-411]ggge"年"m"月"d"日"',
    'h:mm', '[>1000]0.0,"k";0"x"', '0"±"\\1', '"φ"0.00\\×0.0',
]


def test_formats_kind_agrees_with_what_core_applies():
    """種別が「再現済み」なら実際に適用され、「非適用」なら適用されない。
    以前は 0.0"mm"_ が「非適用(解釈できない)」と表示されつつ適用されていた。"""
    from chozu import formats
    samples = _FORMAT_SAMPLES + list(formats.BUILTIN_FORMATS.values())
    for fmt in samples:
        kind, _why = formats.classify(fmt)
        applied = core.should_apply_format(fmt)
        assert (kind in ("literal", "numeric")) == applied, (fmt, kind, applied)


@pytest.mark.parametrize("fmt, kind", [
    ('0.0"mm"_ ', "literal"),
    ('[$-411]0"個"', "literal"),
    ('_ * #,##0_ ;_ * -#,##0_ ', "risky"),
    ('0.00E+00"N"', "risky"),
    ('yyyy"年"m"月"d"日"', "risky"),
])
def test_formats_classify_examples(fmt, kind):
    from chozu import formats
    assert formats.classify(fmt)[0] == kind


# ---------------------------------------------------------------------------
# C1: preview --format json/jsonl が --out-dir に従う
# ---------------------------------------------------------------------------

_PLAIN_TOML = '''
    [ini]
    schema_version = 4
    [P]
    section_headers = [["1.部品", 1]]
    rules = [
      [ { mark = "品番", at = [0, 1], name = "pn" } ],
      [ { mark = "幅", at = [0, 1], name = "w" } ],
    ]
    '''


def _plain_book(wb):
    ws = wb.active
    ws["A1"] = "品番"; ws["B1"] = "X1"
    ws["A3"] = "1.部品"
    ws["A4"] = "幅"; ws["B4"] = 5


@pytest.mark.parametrize("extra, expected", [
    (["--out-dir", "traces"], "traces/trace.jsonl"),          # 以前は無視
    (["-o", "mine.jsonl"], "mine.jsonl"),
    (["--out-dir", "traces", "-o", "mine.jsonl"], "mine.jsonl"),  # -o が優先
    ([], "trace.jsonl"),                                       # 従来どおり
])
def test_preview_json_output_location(tmp_path, monkeypatch, extra, expected):
    from chozu import preview
    xlsx, toml = _write(tmp_path, _PLAIN_TOML, _plain_book)
    monkeypatch.chdir(tmp_path)
    assert preview.main([str(xlsx), "P", "--toml", str(toml),
                         "--format", "jsonl", *extra]) == 0
    written = sorted(str(p.relative_to(tmp_path)).replace(os.sep, "/")
                     for p in tmp_path.rglob("*.jsonl"))
    assert written == [expected]
    rec = json.loads((tmp_path / expected).read_text(encoding="utf-8"))
    assert rec["sheet"] == "Sheet"


def test_preview_html_defaults_unchanged(tmp_path, monkeypatch):
    from chozu import preview
    xlsx, toml = _write(tmp_path, _PLAIN_TOML, _plain_book)
    monkeypatch.chdir(tmp_path)
    assert preview.main([str(xlsx), "P", "--toml", str(toml)]) == 0
    assert (tmp_path / "preview.html").exists()
    assert preview.main([str(xlsx), "P", "--toml", str(toml), "--all"]) == 0
    assert (tmp_path / "out" / "preview" / "preview_P_Sheet.html").exists()


# ---------------------------------------------------------------------------
# C4: セクション見出しのニアミス提案 / 1文字セルの誤検出
# ---------------------------------------------------------------------------

_HEADER_TOML = '''
    [ini]
    schema_version = 4
    [P]
    section_headers = [["1.部品", 1], ["2.検査", 2]]
    rules = [
      [ { mark = "品番", at = [0, 1], name = "pn" } ],
      [ { mark = "幅", at = [0, 1], name = "w" } ],
      [ { mark = "試験時間", at = [0, 1], name = "t" } ],
    ]
    '''


def _header_book(wb):
    ws = wb.active
    ws["A1"] = "品番"; ws["B1"] = "X1"
    ws["A3"] = "1.部品"
    ws["A4"] = "幅"; ws["B4"] = 5
    ws["A6"] = "2.検査(改)"                 # 表記ゆれで見出しが取れない
    ws["A7"] = "試験時間"; ws["B7"] = 30
    ws["A8"] = "備考"; ws["B8"] = "特になし"


def _trace(tmp_path, toml_text, build):
    from chozu import preview
    xlsx, toml = _write(tmp_path, toml_text, build)
    prof = core.load_profile(toml, "P")
    reader = core.WorkbookReader(xlsx, need_formats=False,
                                 normalizer=prof.normalizer)
    index, trace = preview.trace_sheet(reader, prof, "Sheet")
    return xlsx, toml, prof, index, trace


def test_header_near_miss_is_suggested(tmp_path):
    from chozu import preview
    xlsx, toml, prof, index, trace = _trace(tmp_path, _HEADER_TOML,
                                            _header_book)
    assert [rt.ng for rt in trace.rule_traces] == [None, None, "NG1"]
    sug = preview.compute_header_suggestions(index, trace, prof)
    assert list(sug) == [2]                      # 取れているセクションには出さない
    top = sug[2][0]
    assert (top["row"], top["value"], top["header"]) == (6, "2.検査(改)", "2.検査")
    assert top["proposed"] == '["2.検査(改)", 2],'

    # 提案どおりに見出しを足すと、そのセクションのNG1が解消する
    fixed = toml.read_text(encoding="utf-8").replace(
        '["2.検査", 2]', '["2.検査", 2], ' + top["proposed"].rstrip(","))
    toml.write_text(fixed, encoding="utf-8")
    res = core.extract_workbook(xlsx, "P", toml_path=toml)
    assert _row(res)["t"] == "30"
    assert [n for n in res.ngs if n.ng_type == "NG1"] == []


def test_header_suggestion_is_rendered_only_when_given(tmp_path):
    from chozu import preview
    _xlsx, _toml, prof, index, trace = _trace(tmp_path, _HEADER_TOML,
                                              _header_book)
    plain = preview.render_preview(index, trace, prof)
    assert "見出しの候補" not in plain
    sug = preview.compute_header_suggestions(index, trace, prof)
    html = preview.render_preview(index, trace, prof, header_suggestions=sug)
    assert "見出しの候補" in html
    assert "[&quot;2.検査(改)&quot;, 2]," in html      # コピー用の1行
    assert "section_headers に追加" in html


def test_header_suggestion_for_rescued_section(tmp_path):
    """救済(scan_missing_sections)されていても、見出しは未検出なので出す。"""
    from chozu import preview
    toml_text = _HEADER_TOML.replace(
        "[P]", "[P]\n    scan_missing_sections = true")
    _xlsx, _toml, prof, index, trace = _trace(tmp_path, toml_text,
                                              _header_book)
    assert trace.rescued == frozenset({2})
    sug = preview.compute_header_suggestions(index, trace, prof)
    assert sug[2][0]["value"] == "2.検査(改)"


def test_no_header_suggestion_when_all_detected(tmp_path):
    from chozu import preview
    _xlsx, _toml, prof, index, trace = _trace(tmp_path, _PLAIN_TOML,
                                              _plain_book)
    assert preview.compute_header_suggestions(index, trace, prof) == {}


def test_single_character_cells_are_not_near_misses(tmp_path):
    """目印「外径寸法」に対し、1文字のセル「径」「外」が候補に並んでいた。"""
    from chozu import preview

    def build(wb):
        ws = wb.active
        ws["A1"] = "品番"; ws["B1"] = "X1"
        ws["A3"] = "1.部品"
        ws["A4"] = "径"; ws["B4"] = "外"; ws["C4"] = "法"
        ws["A5"] = "外径寸法(mm)"; ws["B5"] = 10
    toml_text = _PLAIN_TOML.replace('mark = "幅"', 'mark = "外径寸法$"')
    _xlsx, _toml, _prof, index, trace = _trace(tmp_path, toml_text, build)
    sug = preview.compute_suggestions(index, trace)
    values = [it["value"] for items in sug.values() for it in items]
    assert values == ["外径寸法(mm)"]


# ---------------------------------------------------------------------------
# A2: GUIのジョブの出力名が重ならない
# ---------------------------------------------------------------------------

def test_job_tag_single_file_keeps_plain_name_once():
    from chozu.uihelpers import job_tag
    taken: list[str] = []
    # ファイルを1件ずつ3回追加する。以前は3件とも "P" になり、同じ
    # output_P.csv を上書きし合っていた。
    for path in ("C:/a/one.xlsx", "C:/a/two.xlsx", "C:/b/two.xlsx"):
        taken.append(job_tag("P", path, taken, prefer_plain=True))
    assert taken == ["P", "P_two", "P_two_2"]


def test_job_tag_many_files_and_case_insensitive():
    from chozu.uihelpers import job_tag
    taken: list[str] = []
    for path in ("d1/Book.xlsx", "d2/book.xlsx", "d3/BOOK.xlsm"):
        taken.append(job_tag("P", path, taken))
    # Windows はファイル名の大文字小文字を区別しないので、別名にする
    assert taken == ["P_Book", "P_book_2", "P_BOOK_3"]
    assert len({t.casefold() for t in taken}) == 3


def test_same_tag_really_overwrites_output(tmp_path):
    """タグが重なると結果が失われること(job_tag が防いでいる事故)の確認。"""
    def book(value):
        def build(wb):
            ws = wb.active
            ws["A1"] = "品番"; ws["B1"] = value
            ws["A3"] = "1.部品"
            ws["A4"] = "幅"; ws["B4"] = 5
        return build
    a, toml = _write(tmp_path, _PLAIN_TOML, book("FIRST"), name="a.xlsx")
    b, _ = _write(tmp_path, _PLAIN_TOML, book("SECOND"), name="b.xlsx")
    out = tmp_path / "out"

    def run(path, tag):
        core.run_extraction(str(path), "P", toml, out_dir=out, out_tag=tag)

    run(a, "P"); run(b, "P")                      # 同じタグ
    assert "FIRST" not in (out / "output_P.csv").read_text(encoding="utf-8-sig")

    from chozu.uihelpers import job_tag
    taken: list[str] = []
    for path in (a, b):
        taken.append(job_tag("P", path, taken, prefer_plain=True))
        run(path, taken[-1])
    texts = [(out / f"output_{t}.csv").read_text(encoding="utf-8-sig")
             for t in taken]
    assert "FIRST" in texts[0] and "SECOND" in texts[1]


# ---------------------------------------------------------------------------
# C2: 使わない品種のエラーでは実行を止めない
# ---------------------------------------------------------------------------

def test_split_by_profile(tmp_path):
    toml = tmp_path / "c.toml"
    toml.write_text(textwrap.dedent('''
        [ini]
        schema_version = 4
        [GOOD]
        section_headers = [["1.部品", 1]]
        rules = [ [ { mark = "品番", at = [0, 1], name = "pn" } ], [] ]
        [BAD]
        section_headers = [["1.部品", 1]]
        rules = [ [ { mark = "品番(", at = [0, 1], name = "pn" } ], [] ]
        [ODD]
        section_headers = [["1.部品", 1]]
        typo_key = 1
        rules = [ [ { mark = "[図|品]番", at = [0, 1], name = "pn" } ], [] ]
        '''), encoding="utf-8")
    msgs = check_messages(toml)
    assert sum(1 for lv, _, _ in msgs if lv == "ERROR") == 1   # BAD の正規表現

    mine, others = check.split_by_profile(msgs, {"GOOD"})
    assert [m for m in mine if m[0] == "ERROR"] == []          # 実行を止めない
    assert {m[1].split("]")[0] + "]" for m in others} == {"[BAD]", "[ODD]"}
    assert mine + others == sorted(mine + others, key=msgs.index)

    mine, others = check.split_by_profile(msgs, {"BAD", "GOOD"})
    assert sum(1 for lv, _, _ in mine if lv == "ERROR") == 1   # 使うなら止める


def test_split_by_profile_keeps_file_level_errors(tmp_path):
    """構文エラーなど品種に属さない指摘は、どの品種で実行しても止める。"""
    toml = tmp_path / "c.toml"
    toml.write_text("[P\nbroken", encoding="utf-8")
    msgs = check_messages(toml)
    mine, others = check.split_by_profile(msgs, {"P"})
    assert [lv for lv, _, _ in mine] == ["ERROR"] and others == []
    assert check.split_by_profile(
        [("WARN", "[ini]", "x")], {"P"}) == ([("WARN", "[ini]", "x")], [])


# ---------------------------------------------------------------------------
# C5: ダッシュボードのラベル幅とマウスホイール
# ---------------------------------------------------------------------------

def _measure(text):
    """全角=12px、半角=6px の等幅フォントを模した幅計算。"""
    return sum(12 if ord(ch) > 0x2E80 else 6 for ch in text)


def test_fit_text_uses_pixel_width_not_character_count():
    from chozu.uihelpers import fit_text
    long_ja = "外径寸法公差確認項目その一二三四五六七八九十"     # 22文字
    # 以前の「20文字で切る」だと 19文字+… = 234px で、142px の列をはみ出す
    assert _measure(long_ja[:19] + "…") > 142
    fitted = fit_text(long_ja, 142, _measure)
    assert fitted.endswith("…") and _measure(fitted) <= 142
    assert _measure(fitted[:-1] + long_ja[len(fitted) - 1] + "…") > 142  # 最長
    # 半角なら同じ幅により多くの文字が入る
    assert len(fit_text("a" * 40, 142, _measure)) > len(fitted)


@pytest.mark.parametrize("text", ["", "幅", "S001", "外径(mm)"])
def test_fit_text_leaves_short_text_alone(text):
    from chozu.uihelpers import fit_text
    assert fit_text(text, 142, _measure) == text


def test_fit_text_handles_tiny_width():
    from chozu.uihelpers import fit_text
    assert fit_text("外径寸法", 5, _measure) == "…"


@pytest.mark.parametrize("delta, button, want", [
    (120, 0, -1), (-120, 0, 1), (360, 0, -3), (-240, 0, 2),   # Windows
    (3, 0, -1), (-1, 0, 1),                                   # macOS
    (0, 4, -1), (0, 5, 1),                                    # X11
    (0, 0, 0),
])
def test_wheel_steps(delta, button, want):
    from chozu.uihelpers import wheel_steps
    assert wheel_steps(delta=delta, button=button) == want
