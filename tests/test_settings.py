# -*- coding: utf-8 -*-
"""GUI が覚える設定と、上書きの確認。"""
import json
import os
import shutil
import time
from pathlib import Path

import pytest

from chozu import i18n, settings

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / "examples" / "realistic_sample.xlsx"
TOML = ROOT / "examples" / "realistic_sample.toml"


@pytest.mark.parametrize("text", [
    "", "{", "[]", "null", '{"options": 3, "recent": "x", "language": 1}',
    '{"options": {"a": "yes"}, "recent": [1, null, ""]}'])
def test_broken_file_means_defaults(text):
    settings.settings_path().write_text(text, encoding="utf-8")
    assert settings.load() == {
        "options": {}, "language": None, "preview": None, "recent": []}


def test_recent_keeps_five_newest_without_duplicates(tmp_path):
    files = [str(tmp_path / f"{i}.toml") for i in range(6)]
    for f in files:
        settings.add_recent(f)
    settings.add_recent(files[3])
    assert settings.load()["recent"] == [files[i] for i in (3, 5, 4, 2, 1)]
    settings.remove_recent(files[5])
    assert files[5] not in settings.load()["recent"]
    settings.update(language="en")
    settings.clear_recent()
    assert settings.load()["recent"] == []
    assert settings.load()["language"] == "en"      # 他の項目は残る


def test_unwritable_place_is_ignored(tmp_path, monkeypatch):
    blocker = tmp_path / "file"
    blocker.write_text("")
    monkeypatch.setenv(settings.ENV_PATH, str(blocker / "gui.json"))
    assert settings.update(language="en") is False
    assert settings.load()["language"] is None


def test_no_temporary_file_is_left():
    settings.update(language="ja")
    folder = settings.settings_path().parent
    assert [p.name for p in folder.iterdir()] == ["gui.json"]


# --------------------------------------------------------------- 画面
@pytest.fixture
def make_app(tmp_path):
    tkinter = pytest.importorskip("tkinter")
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import ui
    apps = []

    def make(toml=TOML):
        for h in [h for h in ui.logger.handlers
                  if isinstance(h, ui.QueueLogHandler)]:
            ui.logger.removeHandler(h)
        a = ui.App()
        a.toml_path.set(str(toml))
        a._reload_varieties()
        a.out_dir.set(str(tmp_path / "out"))
        a.update()
        apps.append(a)
        return a

    yield make
    for a in apps:
        try:
            a.destroy()
        except tkinter.TclError:
            pass                        # テストの中で閉じた


@pytest.fixture
def asked(monkeypatch):
    """確認に「はい/いいえ」で答え、出た文を記録する。"""
    from tkinter import messagebox
    log = []
    log_answer = {"yes": True}

    def ask(title, text, **kw):
        assert kw.get("default") == "no"
        log.append(text)
        return log_answer["yes"]

    monkeypatch.setattr(messagebox, "askyesno", ask)
    log_answer["log"] = log
    return log_answer


def run(app, path=SAMPLE, tag="SPEC"):
    app._clear_jobs()
    iid = app.tree.insert("", "end", values=(str(path), "SPEC", tag, ""))
    app.jobs.append({"path": str(path), "profile": "SPEC", "tag": tag,
                     "iid": iid})
    before = app.worker
    app._run()
    if app.worker is before:
        return False
    end = time.time() + 40
    while app.worker.is_alive() or not app.q.empty():
        assert time.time() < end
        app.update()
        time.sleep(0.02)
    app.update()
    return True


def test_settings_come_back_after_a_run(make_app):
    a = make_app()
    a.language.set(i18n.language_name("en"))
    a._on_language_change()
    a.timestamp.set(True)
    a.debug_mode.set(True)
    a.preview_mode.set(i18n.t("options.preview_ng"))
    assert settings.load()["options"] == {}         # 実行するまでは覚えない
    assert run(a)
    a.destroy()
    i18n.set_language("ja")

    b = make_app()
    assert i18n.get_language() == "en"
    assert b.timestamp.get() and b._preview_key() == "ng"
    assert not b.debug_mode.get()                   # 覚えない
    assert not b.jobs
    # 引き継いだ設定も「初期値から変えた件数」に入り、初期値に戻せる
    assert "1" in b.lbl_changed.cget("text")
    b._reset_details()
    assert not b.timestamp.get()
    # 帳票の名前や出力先は書かない
    text = settings.settings_path().read_text(encoding="utf-8")
    assert SAMPLE.name not in text
    assert set(json.loads(text)) == {"options", "language", "preview",
                                     "recent"}


def test_recent_menu(make_app, asked, tmp_path):
    mine = tmp_path / "mine.toml"
    shutil.copy(TOML, mine)
    a = make_app(mine)
    a._fill_recent()
    assert a.menu_recent.entrycget(0, "state") == "disabled"
    assert run(a)
    a.toml_path.set("")
    a._fill_recent()
    assert "mine.toml" in a.menu_recent.entrycget(0, "label")
    a.menu_recent.invoke(0)
    assert Path(a.toml_path.get()) == mine

    # 見つからないものは、聞いてから外す
    gone = mine.rename(tmp_path / "moved.toml")
    asked["yes"] = False
    a.menu_recent.invoke(0)
    assert len(settings.load()["recent"]) == 1
    asked["yes"] = True
    a.menu_recent.invoke(0)
    assert settings.load()["recent"] == [] and gone.is_file()


def test_overwrite_is_confirmed(make_app, asked, tmp_path):
    out = tmp_path / "out"
    a = make_app()
    assert run(a) and run(a)                # 同じ帳票の出し直しは聞かない
    assert asked["log"] == []

    # 自分で直した CSV は、出し直しでも聞く。「いいえ」なら何も変わらない
    csv = out / "output_SPEC.csv"
    csv.write_text("手で直した", encoding="utf-8")
    os.utime(csv, ns=(1, 1))
    asked["yes"] = False
    assert not run(a)
    assert csv.read_text(encoding="utf-8") == "手で直した"
    assert "output_SPEC.csv" in asked["log"][-1]
    assert "output_SPEC_ng.csv" not in asked["log"][-1]
    asked["yes"] = True
    assert run(a)

    # 別の帳票が同じ名前に書くときは聞く
    other = tmp_path / "other.xlsx"
    shutil.copy(SAMPLE, other)
    n = len(asked["log"])
    assert run(a, other)
    assert len(asked["log"]) == n + 1

    # 画面を開き直したあとも聞く。名前に日時を付けるなら聞かない
    b = make_app()
    n = len(asked["log"])
    b.timestamp.set(True)
    assert run(b) and len(asked["log"]) == n
    b.timestamp.set(False)
    assert run(b) and len(asked["log"]) == n + 1


@pytest.mark.parametrize("lang", ["ja", "en"])
def test_recent_button_sits_between_preview_and_details(make_app, lang):
    a = make_app()
    a.language.set(i18n.language_name(lang))
    a._on_language_change()
    for _key, var in a.detail_options:
        var.set(not var.get())
    a.update()
    assert (a.cmb_preview.winfo_x() < a.btn_recent.winfo_x()
            < a.btn_details.winfo_x())
    right = a.btn_details.winfo_rootx() + a.btn_details.winfo_reqwidth()
    assert right <= a.winfo_rootx() + a.winfo_width()       # 右が切れない
