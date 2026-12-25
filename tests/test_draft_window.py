"""GUI「帳票から設定の下書きを作る」と、`chozu init` との共通部分。"""
import shutil
import time
from pathlib import Path

import pytest

from chozu import scaffold, uihelpers
from chozu.check import check_messages

SAMPLE = Path("examples/realistic_sample.xlsx")


# --- 画面なしで確かめられる部分 -------------------------------------------

def test_make_draft_matches_init(tmp_path):
    a, b = tmp_path / "a.toml", tmp_path / "b.toml"
    res = scaffold.make_draft(SAMPLE, a, sheet="仕様_B202")
    assert res.sheet == "仕様_B202" and res.rules
    assert scaffold.main([str(SAMPLE), "--sheet", "仕様_B202", "-o", str(b)]) == 0
    assert a.read_bytes() == b.read_bytes()
    assert not [m for m in check_messages(a) if m[0] == "ERROR"]


def test_make_draft_writes_nothing_without_rules(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    book, out = tmp_path / "e.xlsx", tmp_path / "e.toml"
    openpyxl.Workbook().save(book)
    out.write_text("大事な設定", encoding="utf-8")
    assert not scaffold.make_draft(book, out).rules
    assert out.read_text(encoding="utf-8") == "大事な設定"


def test_draft_path_never_offers_an_existing_name(tmp_path):
    book = tmp_path / "帳票.xlsx"
    first = uihelpers.draft_path(book, "_下書き")
    assert first == tmp_path / "帳票_下書き.toml"
    first.touch()
    second = uihelpers.draft_path(book, "_下書き")
    assert second.name == "帳票_下書き_2.toml"
    second.touch()
    assert uihelpers.draft_path(book, "_下書き").name == "帳票_下書き_3.toml"


def test_text_editor_command():
    cmd = uihelpers.text_editor_command
    assert cmd("a.toml", "win32") == ["notepad.exe", "a.toml"]
    assert cmd("a.toml", "darwin") == ["open", "-t", "a.toml"]
    assert cmd("a.toml", "linux") == ["xdg-open", "a.toml"]


# --- 画面 -----------------------------------------------------------------

@pytest.fixture
def app():
    tkinter = pytest.importorskip("tkinter")
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import i18n
    from chozu.ui import App
    a = App()
    i18n.set_language("ja")
    yield a
    a.destroy()


def _wait(app, win):
    end = time.time() + 20
    while time.time() < end:
        app.update()
        if not win._busy:
            return
        time.sleep(0.02)
    raise AssertionError("終わりません")


def test_draft_to_preview(app, tmp_path, monkeypatch):
    from chozu import draftwindow
    opened, errors = [], []
    monkeypatch.setattr(draftwindow.webbrowser, "open", opened.append)
    monkeypatch.setattr(draftwindow.messagebox, "showerror",
                        lambda title, msg, **k: errors.append(msg))
    book, out = tmp_path / "帳票.xlsx", tmp_path / "d.toml"
    shutil.copy(SAMPLE, book)
    app.out_dir.set(str(tmp_path / "out"))
    app._open_draft()
    win = app.draft_window
    assert str(win.btn_create["state"]) == "disabled"

    win.load_excel(str(book))
    _wait(app, win)
    assert str(win.cmb_sheet["state"]) == "readonly"       # 複数シート
    win.sheet.set("仕様_B202")
    win.create_draft(str(out))
    _wait(app, win)
    assert out.is_file() and "仕様_B202" in win.lbl_result["text"]
    assert app.toml_path.get() == str(out) and app.profile.get() == "NEW"

    win._preview()
    _wait(app, win)
    assert not errors and len(opened) == 1

    # 手で直して壊れたら、プレビューの代わりに理由を伝える
    out.write_text("壊れた = [", encoding="utf-8")
    win._preview()
    _wait(app, win)
    assert len(errors) == 1 and len(opened) == 1

    app._open_draft()
    assert app.draft_window is win                          # 二重に開かない
    win.destroy()
    app.update()


def test_draft_keeps_config_while_jobs_remain(app, tmp_path):
    before = app.toml_path.get()
    app.jobs.append({"path": "x", "profile": "P", "tag": "P", "iid": "i"})
    app._open_draft()
    win = app.draft_window
    win.load_excel(str(SAMPLE.resolve()))
    _wait(app, win)
    win.create_draft(str(tmp_path / "d.toml"))
    _wait(app, win)
    assert app.toml_path.get() == before
    assert "ジョブ" in win.lbl_result["text"]


def test_draft_button_is_in_the_details(app):
    app.update()
    assert not app.btn_draft.winfo_ismapped()       # たたんでいる間は見えない
    app.btn_details.invoke()
    app.update()
    assert app.btn_draft.winfo_ismapped()
    app.btn_draft.invoke()
    assert app.draft_window.winfo_exists()
