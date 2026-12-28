# -*- coding: utf-8 -*-
"""pytest フィクスチャ: 合成ワークブックと設定TOMLを生成する。

実データ(社内情報)を一切含まず、openpyxl(テスト時のみの開発依存)で
帳票風のシートを組み立ててテストする。

実行方法:
    pip install pytest openpyxl python-calamine
    pytest
"""

import os
import textwrap
import time

import pytest

# メッセージの言語を日本語に固定する。CLI は OS のロケールが日本語でなければ
# 英語でメッセージを出すので、英語の環境(GitHub Actions など)でも日本語の
# 文言を確かめるテストが通るようにする。子プロセスにも引き継がれる。
os.environ["CHOZU_LANG"] = "ja"

# CI で 1 にする。画面があるはずの場所で、飛ばされた GUI のテストを「通った」ことにしないため
_REQUIRE_GUI = os.environ.get("CHOZU_REQUIRE_GUI") == "1"
# 同じく、LibreOffice を入れた CI で 1 にする(.xls / .ods のテスト)
_REQUIRE_SOFFICE = os.environ.get("CHOZU_REQUIRE_SOFFICE") == "1"


@pytest.hookimpl(hookwrapper=True)
def pytest_runtest_makereport(item, call):
    report = (yield).get_result()
    if ((_REQUIRE_GUI or _REQUIRE_SOFFICE) and report.skipped
            and not hasattr(report, "wasxfail")):
        reason = (report.longrepr[2] if isinstance(report.longrepr, tuple)
                  else str(report.longrepr))
        gui = "表示環境がありません" in reason or "tkinter" in reason
        if (_REQUIRE_GUI and gui) or (_REQUIRE_SOFFICE and "soffice" in reason):
            report.outcome = "failed"
            report.longrepr = f"CI では飛ばさない: {reason}"


@pytest.fixture(autouse=True)
def _own_gui_settings(tmp_path_factory, monkeypatch):
    """GUI の覚えた設定を、テストごとの空のファイルにする。

    使っている人の本物の設定を、読みも書きもしないため。"""
    monkeypatch.setenv("CHOZU_GUI_SETTINGS",
                       str(tmp_path_factory.mktemp("gui") / "gui.json"))


@pytest.fixture(autouse=True)
def _reset_message_language():
    """--lang en を渡したテストの後に、言語を日本語へ戻す。"""
    yield
    from chozu import i18n
    i18n.set_language("ja")


# Tcl・Tk の起動用ファイル(init.tcl など)が一時的に読めなかったときのメッセージ
_TCL_STARTUP_ERRORS = (
    "Can't find a usable",
    'invalid command name "tcl_findLibrary"',   # init.tcl が読めず、そこで定義される手続きが無い
    "couldn't read file",       # auto.tcl などが直接読めなかった
)


def _is_tcl_startup_error(e: Exception) -> bool:
    return any(s in str(e) for s in _TCL_STARTUP_ERRORS)


def _retrying_tk() -> None:
    """GitHub Actions の Windows（Python 3.13）で、Tk の窓を作るときにまれに
    「Can't find a usable init.tcl ... couldn't read file ...: No error」や、3.11 では
    「Can't find a usable tk.tcl ... ttk/winTheme.tcl: no such file」で失敗する（ファイルはある。
    init.tcl が読めなかった場合は、そこで定義される tcl_findLibrary が無いとして
    「invalid command name "tcl_findLibrary"」の形でも出る。
    同じテストが別の実行では通る）。テストのときだけ、この失敗に限って作り直す。chozu 本体は変えない。
    chozu.ui の App は tkinter.Tk を継承するので、chozu.ui を読み込む前（ここ）で差し替える。"""
    try:
        import tkinter
    except ImportError:
        return
    base = tkinter.Tk

    class Tk(base):
        def __init__(self, *args, **kwargs):
            for attempt in range(4):
                try:
                    super().__init__(*args, **kwargs)
                    return
                except tkinter.TclError as e:
                    # init.tcl / tk.tcl / ttk のテーマ等、Tcl・Tk の起動用ファイルが一時的に読めない失敗だけ
                    if not _is_tcl_startup_error(e) or attempt == 3:
                        raise
                    time.sleep(0.5 * (attempt + 1))

    tkinter.Tk = Tk


_retrying_tk()

openpyxl = pytest.importorskip("openpyxl")


@pytest.fixture(autouse=True)
def _keep_language():
    """表示言語（chozu.i18n の既定）をテストごとに元へ戻す。

    GUI のテストは OS の言語で表示言語を切り替える（i18n.detect_language）。英語の OS（GitHub Actions の
    Windows など）ではそれが後のテストへ残り、日本語の文言を確かめるテストが落ちていた。"""
    from chozu import i18n
    before = i18n.get_language()
    yield
    i18n.set_language(before)


TEST_TOML = textwrap.dedent("""\
    [ini]
    schema_version = 4

    [TEST]
    section_headers = [["1.部品", 1], ["2.検査", 2]]
    output_columns = [
      ["0.概要", ["発行日", "品番", "特記事項[]"]],
      ["1.部品", ["図番", "幅(mm)", "径(mm)", "上見出し", "材料[]"]],
      ["2.検査", ["試験時間"]],
    ]
    rules = [
      [ # 0.概要
        { mark = "発.*行", at = [0, 1], name = "issue_date", mode = "date" },
        { mark = "品\\\\s*番", at = [0, 1], name = "part_no" },
        { mark = "特記事項*", at = [0, 0, "F", 1], name = "notes", mode = "range", sep = "\\n", required = false },
      ],
      [ # 1.部品
        { mark = ".*図番.*", at = [0, 0], name = "drawing_no" },
        { mark = "幅", at = [0, 2], name = "width" },
        { mark = "径", at = [0, 2], name = "dia", mode = "format" },
        { mark = "上見出し", at = [-1, -1], name = "above_left" },
        { mark = "材料", at = [0, 2], name = "material", occ = 2 },
      ],
      [ # 2.検査
        { mark = "試験時間", at = [0, 2], name = "test_time" },
      ],
    ]
    ignore_words = [["備考"], [], []]
    skip_sheets = ["SKIP_ME"]
    value_replacements = [["^図\\\\s*番\\\\s*[::：]?\\\\s*", ""]]
    """)


def _build_sheet(ws, *, missing_section2=False, no_part_no=False):
    import datetime as dt
    ws["A1"] = "発 行"
    ws["B1"] = dt.datetime(2026, 7, 1)
    ws["A2"] = "品 番"
    if not no_part_no:
        ws["B2"] = "ZZ-100"
    ws["A3"] = "特記事項"
    ws["B4"] = "水濡れ厳禁"
    ws["A5"] = "備考"

    ws["A7"] = "1.部品"
    ws["A8"] = "(図番:F0012)"
    ws["A9"] = "幅"
    ws["C9"] = 8.5
    ws["B10"] = "上見出し"           # [-1,-1] → A9セルではなくA9? → A9=幅…
    ws["A11"] = "径"
    c = ws.cell(row=11, column=3, value=12)
    c.number_format = '"φ"0'         # 前置リテラル → φ12
    ws["A12"] = "材料"
    ws["C12"] = "SUS304,SUS304"      # 1本目(重複表記)
    ws["A13"] = "材料"
    ws["C13"] = "C1100"              # 2本目(occurrence=-2 の対象)

    if not missing_section2:
        ws["A15"] = "2.検査"
        ws["A16"] = "試験時間"
        ws["C16"] = 30


@pytest.fixture(scope="session")
def dataset(tmp_path_factory):
    """(xlsxパス, tomlパス) を返す。"""
    root = tmp_path_factory.mktemp("chozu")
    toml_path = root / "test_config.toml"
    toml_path.write_text(TEST_TOML, encoding="utf-8")

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "OK_SHEET"
    _build_sheet(ws1)
    ws2 = wb.create_sheet("NG_SHEET")
    _build_sheet(ws2, missing_section2=True, no_part_no=True)
    ws3 = wb.create_sheet("SKIP_ME")
    _build_sheet(ws3)
    xlsx_path = root / "test_book.xlsx"
    wb.save(xlsx_path)
    return xlsx_path, toml_path
