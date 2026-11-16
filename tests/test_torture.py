# -*- coding: utf-8 -*-
"""いじわる試験で見つかった不具合の回帰テスト。

壊れたブック・型の違う設定・取り違えた引数など、「正しくない入力」に対して
chozu が (1) 入力を壊さない (2) 黙って結果を失わない (3) 止まらない
(4) 内部の例外ではなく直し方の分かる文で止まる、ことを確かめる。

合成ブックだけを使い、実データ・社内固有の語は含めない。
"""

import csv
import json
import random
import signal
import textwrap
import zipfile

import pytest

openpyxl = pytest.importorskip("openpyxl")

import chozu
from chozu import check, cli, core, dump, ngdiff, preview, scaffold, trial


BASE_TOML = textwrap.dedent('''\
    [ini]
    schema_version = 4

    [P]
    section_headers = [["1.部品", 1]]
    rules = [
      [ { mark = '品番', at = [0, 1], name = "pn" } ],
      [ { mark = '幅$', at = [0, 1], name = "w" } ],
    ]
    ''')

STD = {"A1": "品番", "B1": "X-1", "A3": "1.部品", "A4": "幅", "B4": 8.5}


def _book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    items = sheets.items() if isinstance(sheets, dict) else sheets
    for name, cells in items:
        ws = wb.create_sheet(name)
        for ref, value in cells.items():
            ws[ref] = value
    wb.save(path)
    return path


def _toml(path, text=BASE_TOML):
    path.write_text(text, encoding="utf-8")
    return path


def _rows(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


@pytest.fixture
def std(tmp_path):
    """標準のブックと設定 (xlsx, toml)。"""
    return (_book(tmp_path / "b.xlsx", {"S1": STD}),
            _toml(tmp_path / "c.toml"))


def _cli(capsys, *args):
    """CLIを実行して (終了コード, 標準出力, 標準エラー) を返す。"""
    capsys.readouterr()
    rc = cli.main([str(a) for a in args])
    out = capsys.readouterr()
    return rc, out.out, out.err


class _Timeout(Exception):
    pass


@pytest.fixture
def time_limit():
    """終わらない処理を失敗として検出する(SIGALRM のある環境のみ)。"""
    if not hasattr(signal, "SIGALRM"):
        yield lambda sec: None
        return

    def _raise(*_a):
        raise _Timeout("制限時間内に終わりませんでした")
    old = signal.signal(signal.SIGALRM, _raise)
    try:
        yield signal.alarm
    finally:
        signal.alarm(0)
        signal.signal(signal.SIGALRM, old)


# ---------------------------------------------------------------------------
# 1. 入力を壊さない: 出力先に入力ファイルを指定しても上書きしない
# ---------------------------------------------------------------------------

def test_init_does_not_overwrite_the_input_workbook(std, capsys):
    xlsx, _ = std
    before = xlsx.read_bytes()
    rc, _, err = _cli(capsys, "init", xlsx, "-o", xlsx)
    assert rc == 1 and "入力ファイルと同じ" in err
    assert xlsx.read_bytes() == before


def test_dump_does_not_overwrite_the_input_workbook(std, capsys):
    xlsx, toml = std
    before = xlsx.read_bytes()
    rc, _, err = _cli(capsys, "dump", xlsx, "-o", xlsx)
    assert rc == 1 and "入力ファイルと同じ" in err
    assert xlsx.read_bytes() == before
    # 設定ファイルを出力先にしても同じ
    cfg = toml.read_bytes()
    rc, _, _ = _cli(capsys, "dump", xlsx, "P", "--toml", toml, "-o", toml)
    assert rc == 1 and toml.read_bytes() == cfg


@pytest.mark.parametrize("extra", [[], ["--format", "json"],
                                   ["--format", "jsonl"]])
def test_preview_does_not_overwrite_inputs(std, capsys, extra):
    xlsx, toml = std
    book, cfg = xlsx.read_bytes(), toml.read_bytes()
    for target in (xlsx, toml):
        rc, _, err = _cli(capsys, "preview", xlsx, "P", "--toml", toml,
                          "--sheet", "S1", "-o", target, *extra)
        assert rc == 1 and "入力ファイルと同じ" in err
    assert xlsx.read_bytes() == book and toml.read_bytes() == cfg


def test_dump_leaves_no_empty_output_when_the_book_is_unreadable(
        tmp_path, capsys):
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook", encoding="utf-8")
    out = tmp_path / "d.jsonl"
    rc, _, _ = _cli(capsys, "dump", bad, "-o", out)
    assert rc == 1 and not out.exists()


def test_output_path_that_is_a_directory_is_reported(std, tmp_path, capsys):
    xlsx, toml = std
    for args in (["init", xlsx, "-o", tmp_path],
                 ["dump", xlsx, "-o", tmp_path],
                 ["preview", xlsx, "P", "--toml", toml, "--sheet", "S1",
                  "-o", tmp_path]):
        rc, _, err = _cli(capsys, *args)
        assert rc == 1 and "フォルダ" in err, args


# ---------------------------------------------------------------------------
# 2. 黙って結果を失わない
# ---------------------------------------------------------------------------

def test_batch_same_file_name_in_two_folders_keeps_both_results(
        tmp_path, capsys):
    """a/x.xlsx と b/x.xlsx の出力が同じ名前になり、後者が前者を上書きしていた。"""
    toml = _toml(tmp_path / "c.toml")
    (tmp_path / "a").mkdir()
    (tmp_path / "b").mkdir()
    fa = _book(tmp_path / "a" / "x.xlsx", {"S1": {**STD, "B1": "FROM-A"}})
    fb = _book(tmp_path / "b" / "x.xlsx", {"S1": {**STD, "B1": "FROM-B"}})
    out = tmp_path / "out"
    rc, stdout, _ = _cli(capsys, "extract", fa, fb, "P", "--toml", toml,
                         "--out-dir", out, "--format", "json")
    assert rc == 0
    report = json.loads(stdout)
    csvs = [f["csv"] for f in report["files"]]
    assert len(set(csvs)) == 2                      # 別々のファイル
    values = {_rows(p)[1][1] for p in csvs}
    assert values == {"FROM-A", "FROM-B"}           # どちらも残っている
    assert sorted(p.name for p in out.glob("*_ng.csv")) == [
        "output_P_x_2_ng.csv", "output_P_x_ng.csv"]


def test_batch_distinct_names_are_unchanged(tmp_path):
    """名前が重ならないときの出力名は従来どおり。"""
    toml = _toml(tmp_path / "c.toml")
    fa = _book(tmp_path / "a.xlsx", {"S1": STD})
    fb = _book(tmp_path / "b.xlsx", {"S1": STD})
    res = core.run_batch([fa, fb], "P", toml, out_dir=tmp_path / "o")
    assert sorted(p.name for p, _ in res.outputs.values()) == [
        "output_P_a.csv", "output_P_b.csv"]


def test_diff_rejects_a_file_that_is_not_an_ng_report(std, tmp_path, capsys):
    """本体CSVを渡すと1件も読めず、「NGが全て解消した」差分になっていた。"""
    xlsx = _book(tmp_path / "ng.xlsx", {"S1": {"A1": "品番", "B1": "X"}})
    _, toml = std
    out = tmp_path / "o"
    assert _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                "--out-dir", out)[0] == 0
    ng, main = out / "output_P_ng.csv", out / "output_P.csv"
    assert core.load_ng_csv(ng)                     # NGが在る
    rc, _, err = _cli(capsys, "diff", ng, main)
    assert rc == 1 and "NGレポートの形ではありません" in err
    rc, _, err = _cli(capsys, "diff", ng, toml)
    assert rc == 1 and "NGレポートの形ではありません" in err
    # 正しい組み合わせは従来どおり
    assert _cli(capsys, "diff", ng, ng)[0] == 0


@pytest.mark.parametrize("body, ok", [
    ("h1,h2,h3,h4,h5,h6\n", True),                          # NGなし
    ("", True),
    ("h1,h2,h3,h4,h5,h6\nS1,sec,x,NG1,p,y\n\n", True),      # 空行は無視
    ("h1,h2,h3,h4,h5,h6\nS1,sec,x,NG9,p,y\n", False),       # 未知の種別
    ("h1,h2,h3,h4,h5,h6\nS1,sec,x,ng1,p,y\n", False),
    ("h1,h2,h3,h4,h5,h6\nS1,sec\n", False),                 # 列が足りない
])
def test_load_ng_csv_strict(tmp_path, body, ok):
    p = tmp_path / "n.csv"
    p.write_text(body, encoding="utf-8")
    if ok:
        core.load_ng_csv(p, strict=True)
    else:
        with pytest.raises(chozu.ChozuError):
            core.load_ng_csv(p, strict=True)
    core.load_ng_csv(p)             # 既定(strict=False)は従来どおり読む


def test_load_ng_csv_reports_wrong_encoding_and_reads_long_fields(tmp_path):
    sjis = tmp_path / "s.csv"
    sjis.write_bytes("シート名,区分,項目,NG種別,パターン,必須\n".encode("cp932"))
    with pytest.raises(chozu.ChozuError, match="UTF-8"):
        core.load_ng_csv(sjis)
    # 長い特記事項が UNUSED に入っても読める(csv の既定上限は 131072 文字)
    long = tmp_path / "l.csv"
    long.write_text("h1,h2,h3,h4,h5,h6\nS1,sec,,UNUSED," + "あ" * 200_000
                    + ",\n", encoding="utf-8")
    (rec,) = core.load_ng_csv(long, strict=True)
    assert len(rec.pattern) == 200_000


# ---------------------------------------------------------------------------
# 3. 止まらない・落ちない: 大きさの限度
# ---------------------------------------------------------------------------

def test_far_apart_cells_are_reported_instead_of_killing_the_process(
        tmp_path, capsys):
    """右端と下端に1つずつセルが残ったシート。

    使用範囲が A1:XFD1048576 になり、読み取りライブラリが数百GBを確保
    しようとしてプロセスごと落ちていた(Python から捕捉できない)。
    """
    toml = _toml(tmp_path / "c.toml")
    xlsx = _book(tmp_path / "far.xlsx", [
        ("OK", STD),
        ("FAR", {**STD, "XFD1": "右端", "B1048576": "下端"})])
    rc, stdout, err = _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                           "--out-dir", tmp_path / "o", "--format", "json")
    assert rc == 1
    assert "使用範囲が広すぎて" in err and "'FAR'" in err
    assert "skip_sheets" in err
    assert json.loads(stdout)["kind"] == "error"
    # 案内どおり skip_sheets に入れれば、残りのシートは読める
    toml.write_text(BASE_TOML + 'skip_sheets = ["FAR"]\n', encoding="utf-8")
    res = core.extract_workbook(xlsx, "P", toml)
    assert [r[0] for r in res.rows] == ["OK"]


def test_single_far_cell_still_reads(tmp_path):
    """離れたセルが片方だけなら、範囲は細長いだけなので従来どおり読める。"""
    toml = _toml(tmp_path / "c.toml")
    xlsx = _book(tmp_path / "tall.xlsx", {"S1": {**STD, "B100000": "下"}})
    res = core.extract_workbook(xlsx, "P", toml)
    assert res.rows[0][1] == "X-1"


def test_sheet_extent_without_dimension_tag(tmp_path):
    """<dimension> が無いブックでも、セル参照から範囲を求めて止められる。"""
    src = _book(tmp_path / "src.xlsx",
                {"S1": {**STD, "XFD1": "右端", "B1048576": "下端"}})
    dst = tmp_path / "nodim.xlsx"
    import re
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(
            dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data, n = re.subn(rb"<dimension[^>]*/>", b"", data)
                assert n == 1
            zout.writestr(item, data)
    reader = core.WorkbookReader(dst, need_formats=False)
    with pytest.raises(core.SheetError, match="使用範囲が広すぎて"):
        reader.sheet_index("S1")


def test_huge_range_offset_does_not_hang(tmp_path, time_limit):
    """範囲の終端に巨大な数を書くと、空の行を延々と回り続けていた。"""
    xlsx = _book(tmp_path / "b.xlsx", {"S1": {**STD, "A6": "備考", "B6": "n1",
                                              "B7": "n2"}})
    toml = _toml(tmp_path / "c.toml", textwrap.dedent('''\
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [[], [
          { mark = "備考", at = [0, 1, 1000000, 1], name = "note", mode = "range" },
        ]]
        '''))
    time_limit(20)
    res = core.extract_workbook(xlsx, "P", toml)
    assert res.rows[0][3] == "n1/n2"


@pytest.mark.parametrize("line, needle", [
    ('section_headers = [["1.部品", 100000000]]', "1〜999"),
    ('section_headers = [["1.部品", 0]]', "1〜999"),
    ('section_headers = [["1.部品", -1]]', "1〜999"),
    ('section_headers = [["1.部品", true]]', '["見出し", 番号]'),
])
def test_section_index_out_of_range(tmp_path, time_limit, line, needle):
    """桁を間違えた番号で、行範囲の表を確保しようとしてメモリを使い果たしていた。"""
    toml = _toml(tmp_path / "c.toml",
                 f"[ini]\nschema_version = 4\n[P]\n{line}\nrules = [[]]\n")
    time_limit(10)
    with pytest.raises(core.ProfileError) as e:
        core.load_profile(toml, "P")
    assert needle in str(e.value)


# ---------------------------------------------------------------------------
# 4. 読めないブックは、内部の例外ではなく文で伝える
# ---------------------------------------------------------------------------

def _broken_books(tmp_path):
    good = _book(tmp_path / "good.xlsx", {"S1": STD})
    out = {}
    out["empty"] = tmp_path / "empty.xlsx"
    out["empty"].write_bytes(b"")
    out["text"] = tmp_path / "text.xlsx"
    out["text"].write_text("hello", encoding="utf-8")
    raw = good.read_bytes()
    out["truncated"] = tmp_path / "trunc.xlsx"
    out["truncated"].write_bytes(raw[:len(raw) // 2])
    out["ole"] = tmp_path / "enc.xlsx"            # パスワード付きはこの形
    out["ole"].write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"\0" * 2000)
    out["zip_without_workbook"] = tmp_path / "z.xlsx"
    with zipfile.ZipFile(out["zip_without_workbook"], "w") as z:
        z.writestr("a.txt", "x")
    out["missing"] = tmp_path / "nope.xlsx"
    out["folder"] = tmp_path
    return out


@pytest.mark.parametrize("kind", ["empty", "text", "truncated", "ole",
                                  "zip_without_workbook", "missing",
                                  "folder"])
def test_unreadable_workbook_is_a_message_on_every_command(
        tmp_path, capsys, kind):
    bad = _broken_books(tmp_path)[kind]
    toml = _toml(tmp_path / "c.toml")
    commands = [
        ["extract", bad, "P", "--toml", toml, "--out-dir", tmp_path / "o"],
        ["preview", bad, "P", "--toml", toml, "--out-dir", tmp_path / "pv"],
        ["preview", bad, "P", "--toml", toml, "--format", "jsonl",
         "-o", tmp_path / "t.jsonl"],
        ["dump", bad],
        ["init", bad, "-o", tmp_path / "gen.toml"],
        ["try", bad, "--mark", "a", "--at", "0,1"],
    ]
    for args in commands:
        rc, _, err = _cli(capsys, *args)
        assert rc == 1, args
        assert err.startswith("エラー:"), (args, err)
        assert "Traceback" not in err, args


def test_unreadable_workbook_gives_json_error_to_json_callers(
        tmp_path, capsys):
    """--format json の呼び出し側が、空の出力を受け取らないこと。"""
    bad = tmp_path / "bad.xlsx"
    bad.write_text("x", encoding="utf-8")
    toml = _toml(tmp_path / "c.toml")
    rc, stdout, _ = _cli(capsys, "extract", bad, "P", "--toml", toml,
                         "--out-dir", tmp_path / "o", "--format", "json")
    doc = json.loads(stdout)
    assert rc == 1 and doc["kind"] == "error"
    assert doc["error_type"] == "SheetError" and "bad.xlsx" in doc["message"]


def test_damaged_sheet_names_the_sheet(tmp_path):
    src = _book(tmp_path / "src.xlsx", [("S1", STD), ("S2", STD)])
    dst = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(
            dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet2.xml":
                data = data[:len(data) // 2]
            zout.writestr(item, data)
    toml = _toml(tmp_path / "c.toml")
    with pytest.raises(core.SheetError, match="'S2'"):
        core.extract_workbook(dst, "P", toml)


def test_unknown_sheet_is_a_message(std, capsys):
    xlsx, toml = std
    for args in (["preview", xlsx, "P", "--toml", toml, "--sheet", "nope"],
                 ["init", xlsx, "--sheet", "nope"]):
        rc, _, err = _cli(capsys, *args)
        assert rc == 1 and "'nope'" in err and "'S1'" in err, args


def test_batch_keeps_going_past_an_unreadable_book(std, tmp_path, capsys):
    xlsx, toml = std
    bad = tmp_path / "bad.xlsx"
    bad.write_text("x", encoding="utf-8")
    rc, stdout, _ = _cli(capsys, "extract", bad, xlsx, "P", "--toml", toml,
                         "--out-dir", tmp_path / "o", "--format", "json")
    doc = json.loads(stdout)
    assert rc == 1
    assert [f["source"].endswith("b.xlsx") for f in doc["files"]] == [True]
    assert len(doc["failed"]) == 1 and "bad.xlsx" in doc["failed"][0]["source"]


def test_no_matching_input_is_a_message(tmp_path, capsys):
    toml = _toml(tmp_path / "c.toml")
    rc, _, err = _cli(capsys, "extract", tmp_path / "zz*.xlsx", "P",
                      "--toml", toml, "--out-dir", tmp_path / "o")
    assert rc == 1 and "一致するファイルがありません" in err
    assert "Traceback" not in err


# ---------------------------------------------------------------------------
# 5. 書けない出力先・誤った引数
# ---------------------------------------------------------------------------

def test_unwritable_output_is_a_message(std, tmp_path, capsys):
    xlsx, toml = std
    out = tmp_path / "o"
    out.mkdir()
    (out / "output_P.csv").mkdir()          # 出力名と同じ名前のフォルダ
    rc, stdout, err = _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                           "--out-dir", out, "--format", "json")
    assert rc == 1 and err.startswith("エラー:") and "Traceback" not in err
    assert json.loads(stdout)["kind"] == "error"
    # 出力フォルダの位置にファイルが在る
    f = tmp_path / "f"
    f.write_text("x")
    rc, _, err = _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                      "--out-dir", f)
    assert rc == 1 and "Traceback" not in err


def test_permission_error_mentions_excel(monkeypatch, std, tmp_path, capsys):
    """Excelで開いたままの出力先(Windowsでは PermissionError になる)。"""
    xlsx, toml = std

    def deny(*_a, **_k):
        raise PermissionError(13, "Permission denied", "output_P.csv")
    monkeypatch.setattr(core, "save_csv", deny)
    rc, _, err = _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                      "--out-dir", tmp_path / "o")
    assert rc == 1 and "Excel" in err and "Traceback" not in err


@pytest.mark.parametrize("args, needle", [
    (["--lang", "xx"], "--lang"),
    (["--tag", "../../esc"], "--tag"),
    (["--tag", "a/b"], "--tag"),
])
def test_bad_extract_arguments_are_usage_errors(std, tmp_path, capsys, args,
                                                needle):
    xlsx, toml = std
    with pytest.raises(SystemExit) as e:
        cli.main(["extract", str(xlsx), "P", "--toml", str(toml),
                  "--out-dir", str(tmp_path / "o"), *args])
    assert e.value.code == 2
    assert needle in capsys.readouterr().err
    assert not (tmp_path / "esc.csv").exists()


def test_empty_tag_still_means_default(std, tmp_path, capsys):
    xlsx, toml = std
    rc, _, _ = _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                    "--out-dir", tmp_path / "o", "--tag", "")
    assert rc == 0 and (tmp_path / "o" / "output_P.csv").exists()


def test_try_rejects_non_numeric_offsets(std, capsys):
    """--at x,y が黙って受け付けられ、「目印が当たらない」結果になっていた。"""
    xlsx, _ = std
    rc, _, err = _cli(capsys, "try", xlsx, "--mark", "品番", "--at", "x,y")
    assert rc == 1 and "at の要素は整数" in err
    rc, _, err = _cli(capsys, "try", xlsx, "--mark", "品番", "--at", "0,F")
    assert rc == 1 and '"F"' in err


# ---------------------------------------------------------------------------
# 6. 設定ファイルの読み方
# ---------------------------------------------------------------------------

def test_toml_with_bom_is_read(std, tmp_path, capsys):
    """Windowsのメモ帳で保存した設定(BOM付きUTF-8)が構文エラーになっていた。"""
    xlsx, _ = std
    toml = tmp_path / "bom.toml"
    toml.write_bytes(b"\xef\xbb\xbf" + BASE_TOML.encode("utf-8"))
    assert core.load_profile(toml, "P").name == "P"
    assert core.list_profiles(toml) == ["P"]
    assert [m for m in check.check_messages(toml) if m[0] == "ERROR"] == []
    rc, _, _ = _cli(capsys, "extract", xlsx, "P", "--toml", toml,
                    "--out-dir", tmp_path / "o")
    assert rc == 0


@pytest.mark.parametrize("encoding", ["utf-16", "cp932"])
def test_toml_in_another_encoding_says_how_to_fix(tmp_path, capsys, encoding):
    toml = tmp_path / "c.toml"
    toml.write_bytes(BASE_TOML.encode(encoding))
    with pytest.raises(core.ProfileError, match="UTF-8"):
        core.load_profile(toml, "P")
    rc, out, err = _cli(capsys, "check", toml)
    assert rc == 1 and "UTF-8" in out + err and "Traceback" not in err


def test_toml_path_that_is_a_folder(tmp_path, capsys):
    with pytest.raises(core.ProfileError, match="読めません"):
        core.load_profile(tmp_path, "P")
    rc, _, err = _cli(capsys, "check", tmp_path)
    assert rc == 1 and "Traceback" not in err


@pytest.mark.parametrize("value", ['"4"', "true", "[4]"])
def test_schema_version_must_be_a_number(tmp_path, capsys, value):
    """schema_version = "4" が「4 は未対応(対応: 4)」と報告され、check は落ちていた。"""
    toml = _toml(tmp_path / "c.toml",
                 BASE_TOML.replace("schema_version = 4",
                                   f"schema_version = {value}"))
    with pytest.raises(core.ProfileError, match="整数で書きます"):
        core.load_profile(toml, "P")
    rc, out, err = _cli(capsys, "check", toml, "--format", "json")
    assert rc == 1 and "Traceback" not in err
    codes = {m["code"] for m in json.loads(out)["messages"]}
    assert "schema-version-unsupported" in codes


# ---------------------------------------------------------------------------
# 7. 型の違う設定: 黙って別の意味で動かない
# ---------------------------------------------------------------------------

def _profile(extra="", rule='{ mark = "品番", at = [0, 1], name = "pn" }',
             when=""):
    return (f'[ini]\nschema_version = 4\n[P]\n'
            f'section_headers = [["1.部品", 1]]\n'
            f'rules = [[ {rule} ], []]\n{extra}\n{when}\n')


@pytest.mark.parametrize("text, needle", [
    # 以前は黙って別の意味で動いていたもの
    (_profile('skip_sheets = "表紙"'), "skip_sheets は配列"),
    (_profile('skip_sheets = [2024]'), "引用符"),
    (_profile('value_replacements = ["ab"]'), "value_replacements"),
    (_profile('value_replacements = [["a", "b", "c"]]'), "value_replacements"),
    (_profile('ignore_words = "以上"'), "ignore_words"),
    (_profile('cleanup = "strip"'), "cleanup は配列"),
    (_profile('scan_missing_sections = "no"'), "true / false"),
    (_profile(when='[P.when.c]\nrule = "pn"\nin = "ab"'), "in は文字列の配列"),
    (_profile(when='[P.when.c]\nrule = "pn"\nequals = 1'), "equals は文字列"),
    (_profile(rule='{ mark = "品番", at = [0, 1.5], name = "pn" }'),
     "at の要素は整数"),
    (_profile(rule='{ mark = "品番", at = [true, 1], name = "pn" }'),
     "at の要素は整数"),
    (_profile(rule='{ mark = "品番", at = [0, 1], name = "pn", occ = 1.5 }'),
     "occ は 0 以外の整数"),
    (_profile(rule='{ mark = "品番", at = [0, 1], name = "pn", occ = true }'),
     "occ は 0 以外の整数"),
    (_profile(rule='{ mark = "品番", at = [0, 1], name = 5 }'), "name は文字列"),
    (_profile(rule='{ mark = "品番", at = [0, 1], name = "" }'), "name が空"),
    # 以前は抽出の途中で落ちていたもの
    (_profile(rule='{ mark = "品番", at = [0, "F"], name = "pn" }'),
     'mode = "range" でだけ'),
    (_profile(rule='{ mark = "品番", at = "01", name = "pn" }'), "at は配列"),
    (_profile(rule='{ mark = "品番", at = [0, 1], name = "pn", mode = "range" }'),
     "4要素"),
    (_profile(rule='{ mark = "品番", at = [0, 99999999], name = "pn" }'),
     "大きすぎ"),
    (_profile('value_replacements = [["a", "\\\\"]]'), "正規表現エラー"),
    # 以前は読み込みの途中で落ちていたもの
    (_profile(rule='{ mark = 5, at = [0, 1], name = "pn" }'), "mark は文字列"),
    (_profile(rule='{ mark = "品番", at = [0, 1], name = "pn", mode = [] }'),
     "mode は文字列"),
    (_profile('output_columns = "x"'), "output_columns"),
    (_profile('include = "common"'), "include は配列"),
    ('P = 5\n[ini]\nschema_version = 4\n', "テーブルではありません"),
    ('[ini]\nschema_version = 4\n[P]\nsection_headers = 5\nrules = [[]]\n',
     "section_headers"),
    ('[ini]\nschema_version = 4\n[P]\nsection_headers = [["a", 1]]\nrules = 5\n',
     "rules"),
    ('[ini]\nschema_version = 4\n[P]\nsection_headers = [["a", 1]]\n'
     'rules = [5]\n', "ルールの配列"),
    ('rule_groups = 5\n[ini]\nschema_version = 4\n[P]\n'
     'section_headers = [["a", 1]]\nrules = [[]]\n', "rule_groups"),
    (_profile(when='[P.when]\nc = 5'), "テーブルです"),
])
def test_wrong_typed_config_is_a_profile_error(tmp_path, text, needle):
    toml = _toml(tmp_path / "c.toml", text)
    with pytest.raises(core.ProfileError) as e:
        core.load_profile(toml, "P")
    assert needle in str(e.value), str(e.value)
    # check も落ちずに、同じ内容をエラーとして返す
    report = check.check_report(toml)
    assert report["ok"] is False


def test_valid_forms_are_still_accepted(tmp_path):
    """型の検証が、正しい書き方を巻き込んで拒否していないこと。"""
    toml = _toml(tmp_path / "c.toml", textwrap.dedent('''\
        [ini]
        schema_version = 4
        [rule_groups.common]
        rules = [[ { mark = "発行", at = [-1, -2], name = "iss", required = false } ]]
        [P]
        include = ["common"]
        section_headers = [["1.部品", 1], [2024, 2]]
        rules = [
          [ { mark = '品番', at = [0, 1], name = "pn", occ = -1, column = "品番" } ],
          [ { mark = "備考", at = [0, 1, "F", "F"], name = "note", mode = "range", sep = "" },
            { mark = "種別", at = [0, 1], name = "kind", allow_empty = true },
            { mark = "径", at = [0, 1], name = "dia", mode = "format", required = "is_a" },
            { mark = "印", at = [0, 1], name = "stamp", output = false } ],
          [],
        ]
        ignore_words = [["以上", 100], [], [1.5]]
        skip_sheets = ["表紙"]
        value_replacements = [["mm$", ""]]
        cleanup = []
        text_normalize = "nfkc"
        scan_missing_sections = true
        [P.when.is_a]
        rule = "kind"
        in = ["a", "b"]
        [P.when.not_a]
        none_of = ["is_a"]
        '''))
    prof = core.load_profile(toml, "P")
    assert [len(g) for g in prof.rules] == [2, 4, 0]


_JUNK = [True, 0, -1, 2 ** 70, 1.5, float("inf"), "", "x", "(", "\\", "F",
         [], [[]], [1], ["x"], [[1, 2]], [["x", 1]], {}, {"a": 1}, [{}],
         [{"mark": 1}], ["x", "y", "z"], [0, "F"]]

_FUZZ_BASE = {
    "ini": {"schema_version": 4},
    "rule_groups": {"common": {"rules": [
        [{"mark": "品番", "at": [0, 1], "name": "pn"}]]}},
    "P": {
        "include": ["common"],
        "section_headers": [["1.部品", 1]],
        "rules": [
            [{"mark": "発行", "at": [0, 1], "name": "iss", "required": False}],
            [{"mark": "幅$", "at": [0, 1], "name": "w", "column": "幅",
              "occ": 1},
             {"mark": "径", "at": [0, 1], "name": "dia", "mode": "format",
              "required": "is_a"},
             {"mark": "種別", "at": [0, 1], "name": "kind"},
             {"mark": "備考", "at": [0, 1, "F", 1], "name": "note",
              "mode": "range", "sep": "/", "allow_empty": True},
             {"mark": "日", "at": [0, 1], "name": "day", "mode": "date",
              "output": True}]],
        "ignore_words": [["x"], ["y"]],
        "skip_sheets": ["skip"],
        "value_replacements": [["a", "b"]],
        "cleanup": ["strip"],
        "text_normalize": "ja",
        "scan_missing_sections": False,
        "output_columns": [["0.概要", ["pn", "iss"]],
                           ["1.部品", ["幅", "dia", "kind", "note", "day"]]],
        "when": {"is_a": {"rule": "kind", "equals": "a"},
                 "is_b": {"rule": "kind", "in": ["b"]},
                 "m": {"rule": "kind", "matches": "a"},
                 "comp": {"all_of": ["is_a"], "any_of": ["is_b", "m"],
                          "none_of": ["is_b"]}},
    },
}


def _toml_value(v):
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return "inf" if v == float("inf") else repr(v)
    if isinstance(v, str):
        return json.dumps(v, ensure_ascii=False)
    if isinstance(v, (list, tuple)):
        return "[" + ", ".join(_toml_value(x) for x in v) + "]"
    if isinstance(v, dict):
        return "{ " + ", ".join(f"{json.dumps(str(k))} = {_toml_value(x)}"
                                for k, x in v.items()) + " }"
    raise TypeError(type(v))


def _toml_dumps(d, prefix=()):
    lines, subs = [], []
    for k, v in d.items():
        if isinstance(v, dict):
            subs.append((k, v))
        else:
            lines.append(f"{json.dumps(str(k))} = {_toml_value(v)}")
    out = []
    if prefix:
        out.append("[" + ".".join(json.dumps(str(p)) for p in prefix) + "]")
    out += lines
    for k, v in subs:
        out.append(_toml_dumps(v, prefix + (k,)))
    return "\n".join(out)


def _paths(o, pre=()):
    if pre:
        yield pre
    if isinstance(o, dict):
        for k in o:
            yield from _paths(o[k], pre + (k,))
    elif isinstance(o, list):
        for i in range(len(o)):
            yield from _paths(o[i], pre + (i,))


def test_config_fuzz_never_crashes_or_hangs(tmp_path, time_limit):
    """設定のあらゆる位置を型の違う値に置き換える(約2800通り)。

    許されるのは「読めて抽出できる」か「ChozuError で断る」のどちらかだけ。
    内部の例外(TypeError 等)や、終わらない処理は不具合。check も同じ。
    """
    import copy
    xlsx = _book(tmp_path / "b.xlsx", {"S1": {
        **STD, "A5": "径", "B5": 12, "A6": "種別", "B6": "a",
        "A7": "備考", "B7": "n1", "B8": "n2", "A9": "日", "B9": 46000}})
    toml = tmp_path / "c.toml"
    tried = accepted = 0
    for path in list(_paths(_FUZZ_BASE)):
        for junk in _JUNK:
            cfg = copy.deepcopy(_FUZZ_BASE)
            node = cfg
            for key in path[:-1]:
                node = node[key]
            node[path[-1]] = junk
            toml.write_text(_toml_dumps(cfg), encoding="utf-8")
            tried += 1
            where = f"{path} = {junk!r}"
            time_limit(20)
            try:
                report = check.check_report(toml)       # 落ちないこと
                assert isinstance(report["messages"], list), where
                try:
                    core.extract_workbook(xlsx, "P", toml, workers=1)
                    preview.collect_traces(xlsx, "P", toml)
                    accepted += 1
                except chozu.ChozuError:
                    pass
            except _Timeout:
                pytest.fail(f"終わりません: {where}")
            except Exception as e:      # noqa: BLE001 - 何が出ても不具合
                pytest.fail(f"{type(e).__name__}: {e} ← {where}")
            finally:
                time_limit(0)
    assert tried > 2500
    assert 0 < accepted < tried


# ---------------------------------------------------------------------------
# 8. プレビューHTML
# ---------------------------------------------------------------------------

def test_preview_script_block_survives_hostile_names(tmp_path):
    """項目名や目印に </script> が入ると、埋め込みスクリプトが途切れていた。"""
    hostile = '</script><script>alert(1)</script>'
    xlsx = _book(tmp_path / "b.xlsx", {"S1": {
        "A1": hostile, "B1": hostile + "値", "A3": "1.部品",
        "D9": "<img src=x onerror=alert(2)>"}})
    toml = _toml(tmp_path / "c.toml", textwrap.dedent('''\
        [ini]
        schema_version = 4
        [P]
        section_headers = [["1.部品", 1]]
        rules = [
          [ { mark = '</script>', at = [0, 1], name = "</script><script>alert(3)</script>" } ],
          [],
        ]
        '''))
    (path,) = preview.build_previews(xlsx, "P", toml, which="all",
                                     out_dir=tmp_path / "pv")
    html = path.read_text(encoding="utf-8")
    assert html.count("<script>") == 1 and html.count("</script>") == 1
    assert "<img src=x" not in html
    assert "alert(3)" in html           # 名前自体は(無害な形で)載っている


@pytest.mark.parametrize("name, same", [
    ("S001", True), ("部品 表(1)", True), ("a.b", True),
    ("a<b>", False), ('q"q', False), ("p|p", False), ("dot.", False),
    ("CON", False), ("nul", False), ("a/b", False), ("", False),
])
def test_safe_filename(name, same):
    safe = core.safe_filename(name)
    assert (safe == name) is same
    assert safe and not set(safe) & set('<>:"/\\|?*')
    assert not safe.endswith((" ", "."))


def test_safe_filename_keeps_similar_names_apart():
    assert core.safe_filename("a<b") != core.safe_filename("a>b")


def test_preview_files_for_sheet_names_windows_cannot_store(tmp_path):
    """Excelのシート名には < > " | が使える。そのままではWindowsで書き出せない。"""
    names = ["a<b>", 'q"q', "p|p", "普通"]
    xlsx = _book(tmp_path / "b.xlsx", [(n, STD) for n in names])
    toml = _toml(tmp_path / "c.toml")
    written = preview.build_previews(xlsx, "P", toml, which="all",
                                     out_dir=tmp_path / "pv")
    assert len(written) == len(names) == len({p.name for p in written})
    for p in written:
        assert not set(p.name) & set('<>:"|?*')
    assert (tmp_path / "pv" / "preview_P_普通.html").exists()


# ---------------------------------------------------------------------------
# 9. init
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("name", ['a.b c"d', "製造", "x y", "A-1_b"])
def test_init_profile_name_gives_a_loadable_config(std, tmp_path, capsys,
                                                   name):
    """英数字以外を含むプロファイル名で、読めないTOMLを生成していた。"""
    xlsx, _ = std
    out = tmp_path / "gen.toml"
    rc, _, _ = _cli(capsys, "init", xlsx, "--profile-name", name, "-o", out)
    assert rc == 0
    assert core.list_profiles(out) == [name]
    core.load_profile(out, name)


@pytest.mark.parametrize("name", ["", "  ", "ini", "meta", "rule_groups",
                                  "a\nb"])
def test_init_rejects_unusable_profile_names(std, tmp_path, capsys, name):
    xlsx, _ = std
    out = tmp_path / "gen.toml"
    rc, _, err = _cli(capsys, "init", xlsx, "--profile-name", name, "-o", out)
    assert rc == 1 and "--profile-name" in err and not out.exists()


def test_init_annotated_book_problems_are_messages(std, tmp_path, capsys):
    xlsx, toml = std
    for teacher in (tmp_path / "nope.xlsx", toml):
        rc, _, err = _cli(capsys, "init", xlsx, "--annotated", teacher,
                          "-o", tmp_path / "gen.toml")
        assert rc == 1 and "教師ブック" in err and "Traceback" not in err


def test_init_survives_awkward_labels(tmp_path, capsys):
    xlsx = _book(tmp_path / "w.xlsx", {"S": {
        "A1": 'la"bel\\x', "B1": 1, "A2": "改\n行", "B2": 2,
        "A3": "'q'", "B3": 3, "A4": "[a](b)*+?", "B4": 4}})
    out = tmp_path / "gen.toml"
    assert _cli(capsys, "init", xlsx, "-o", out)[0] == 0
    res = core.extract_workbook(xlsx, "NEW", out)
    assert res.rows[0][1:5] == ["1", "2", "3", "4"]


# ---------------------------------------------------------------------------
# 10. 不変条件(乱数で作った帳票と設定)
# ---------------------------------------------------------------------------

_LABELS = ["品番", "品 番", "外径", "外径公差", "幅", "幅(mm)", "材料", "備考",
           "種別", "日付", "承認", "数量", "長さ", "No.", "Ａ"]
_HEADERS = ["1.部品", "2.検査", "3.備考"]
_VALUES = ["X-1", "a", "b", "(F12)", "A,A", " sp ", "None", "NG1", "１２",
           "8.5mm", "特殊", "標準"]


def _random_book(r, path, nsheets):
    import datetime as dt
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for i in range(nsheets):
        ws = wb.create_sheet(f"S{i:03d}")
        rows = r.randint(0, 12)
        header_rows = {}
        for h in _HEADERS:
            if r.random() < .8 and rows:
                header_rows.setdefault(r.randint(1, rows), h)
        for row in range(1, rows + 1):
            for col in range(1, 6):
                k = r.random()
                if k < .30:
                    v = r.choice(_LABELS)
                elif k < .50:
                    v = r.choice(_VALUES)
                elif k < .60:
                    v = r.choice([1, 8.5, 0, -3, 1e10, 46000, 12.0])
                elif k < .64:
                    v = r.choice([dt.date(2026, 3, 1), True, False])
                else:
                    continue
                cell = ws.cell(row, col, v)
                if (isinstance(v, (int, float)) and not isinstance(v, bool)
                        and r.random() < .5):
                    cell.number_format = r.choice(
                        ['0"mm"', "0.000", "#,##0", "0%", "yyyy/mm/dd",
                         '"φ"0.0', "General"])
            if row in header_rows:
                ws.cell(row, r.choice([1, 1, 2]), header_rows[row])
    wb.save(path)


def _random_config(r):
    nsec = r.randint(1, 3)
    names = []

    def rule(i, s):
        mode = r.choice(["text"] * 5 + ["date", "format", "range"])
        mark = r.choice(["品番", r"品\s*番", "外径", "外径$", "幅", "材料",
                         "備考", "種別", "日付", "承認", "数量", "長さ",
                         r"No\.", ".", "A"])
        ru = {"mark": mark, "name": f"r{s}_{i}"}
        if mode == "range":
            ru["at"] = [r.randint(-1, 1), r.randint(-1, 2),
                        r.choice([0, 1, 2, "F"]), r.choice([0, 1, 2, "F"])]
            if r.random() < .5:
                ru["sep"] = r.choice(["/", "\n", "", ","])
        else:
            ru["at"] = [r.randint(-2, 2), r.randint(-2, 2)]
        if mode != "text":
            ru["mode"] = mode
        if r.random() < .3:
            ru["occ"] = r.choice([1, 2, -1, -2])
        if r.random() < .3:
            ru["required"] = r.choice([False, True, "c1", "c2", "comp"])
        if r.random() < .15:
            ru["allow_empty"] = True
        if r.random() < .1:
            ru["output"] = False
        names.append(ru["name"])
        return ru

    rules = [[rule(i, s) for i in range(r.randint(0, 4))]
             for s in range(nsec + 1)]
    if not names:
        rules[0].append({"mark": "品番", "at": [0, 1], "name": "r0_x"})
        names.append("r0_x")
    prof = {"section_headers": [[_HEADERS[i], i + 1] for i in range(nsec)],
            "rules": rules}
    if r.random() < .3:
        prof["scan_missing_sections"] = True
    if r.random() < .3:
        prof["ignore_words"] = [[r.choice(_VALUES[:5] + _LABELS[:4])]
                                for _ in range(nsec + 1)]
    if r.random() < .2:
        prof["cleanup"] = r.sample(["strip", "unwrap_brackets",
                                    "dedupe_list"], r.randint(0, 3))
    if r.random() < .2:
        prof["text_normalize"] = r.choice(["ja", "nfkc", "casefold", "none"])
    prof["when"] = {
        "c1": {"rule": r.choice(names), "equals": r.choice(_VALUES[:4])},
        "c2": {"rule": r.choice(names), "matches": r.choice(["X", ".", "a|b"])},
        "comp": ({"all_of": ["c1"], "none_of": ["c2"]} if r.random() < .5
                 else {"any_of": ["c1", "c2"]})}
    return {"ini": {"schema_version": 4}, "P": prof}


@pytest.mark.parametrize("seed", range(40))
def test_random_forms_keep_the_invariants(tmp_path, seed):
    """乱数で作った帳票と設定で、4つの不変条件を確かめる。

    (a) 2回実行して同じ結果 (b) 逐次と並列で同じ結果(I1)
    (c) どの行もヘッダと同じ列数(I2)
    (d) プレビューのトレースと抽出結果が、値・NG・余りセルの全てで一致
    """
    r = random.Random(seed)
    nsheets = 70 if seed % 8 == 0 else r.choice([1, 3, 6])
    xlsx, toml = tmp_path / "b.xlsx", tmp_path / "c.toml"
    _random_book(r, xlsx, nsheets)
    toml.write_text(_toml_dumps(_random_config(r)), encoding="utf-8")
    prof = core.load_profile(toml, "P")

    def snap(res):
        return res.rows, [vars(n) for n in res.ngs]
    a = core.extract_workbook(xlsx, "P", toml, workers=1)
    assert snap(a) == snap(core.extract_workbook(xlsx, "P", toml, workers=1))
    if nsheets >= 64:       # 64枚以上で実際に並列になる
        assert snap(a) == snap(core.extract_workbook(xlsx, "P", toml,
                                                     workers=3))
    width = len(a.header_rows[1]) + 1
    assert all(len(row) == width for row in a.rows)

    traces = preview.collect_traces(xlsx, "P", toml)
    assert [t["sheet"] for t in traces] == [row[0] for row in a.rows]
    for tr, row in zip(traces, a.rows):
        want, want_ng = [], []
        for s in range(len(prof.rules)):
            for ru in (q for q in tr["rules"] if q["section"] == s):
                if ru["ng"]:
                    want_ng.append((ru["name"], ru["ng"]))
                if not ru["output"]:
                    continue
                if ru["ng"] in ("NG1", "NG2"):
                    want.append(ru["ng"])
                elif ru["ng"] or ru["value"] is None:
                    want.append("")
                else:
                    want.append(ru["value"])
            want += [None, None]            # missing_info0 / missing_info1
        got = row[1:]
        assert len(got) == len(want)
        assert [g for g, w in zip(got, want) if w is not None] == [
            w for w in want if w is not None], tr["sheet"]
        mine = [n for n in a.ngs if n.sheet == tr["sheet"]]
        assert sorted((n.name, n.ng_type) for n in mine
                      if n.ng_type != "UNUSED") == sorted(want_ng)
        sec_name = {s["index"]: s["name"] for s in tr["sections"]}
        assert {(n.section, n.pattern) for n in mine
                if n.ng_type == "UNUSED"} == {
            (sec_name.get(u["section"], "0.概要"), u["text"])
            for u in tr["unused"]}


# ---------------------------------------------------------------------------
# 11. 値として現れる、まぎらわしいもの(現在の動作の固定)
# ---------------------------------------------------------------------------

def test_values_survive_csv_round_trip(tmp_path):
    """カンマ・引用符・改行・式のように見える値が、CSVを通しても変わらない。"""
    nasty = ['a,"b"\nc', "'=cmd|' /C calc'!A0", "@SUM(1)", "  前後  ",
             "が é", "＝全角"]
    sheets = [(f"S{i}", {**STD, "B1": v}) for i, v in enumerate(nasty)]
    xlsx = _book(tmp_path / "b.xlsx", sheets)
    toml = _toml(tmp_path / "c.toml", BASE_TOML + "cleanup = []\n")
    run = core.run_extraction(xlsx, "P", toml, out_dir=tmp_path / "o")
    rows = _rows(run.csv_path)
    assert [r[1] for r in rows[1:]] == nasty
    assert {len(r) for r in rows} == {len(rows[0])}


def test_awkward_sheet_names_survive(tmp_path):
    names = ["a,b", 'q"q', "<s>&", " lead", "ＺＥＮ", "😀", "NG1", "#x",
             "=1+1", "x" * 31, "123", "None"]
    xlsx = _book(tmp_path / "b.xlsx", [(n, STD) for n in names])
    toml = _toml(tmp_path / "c.toml")
    run = core.run_extraction(xlsx, "P", toml, out_dir=tmp_path / "o")
    assert [r[0] for r in _rows(run.csv_path)[1:]] == names
    # NGレポートを読み戻しても、"#" で始まるシートの行を落とさない
    xlsx2 = _book(tmp_path / "ng.xlsx", [(n, {"A1": "品番"}) for n in names])
    run = core.run_extraction(xlsx2, "P", toml, out_dir=tmp_path / "o2")
    loaded = core.load_ng_csv(run.ng_path, strict=True)
    assert {n.sheet for n in loaded} == set(names)
