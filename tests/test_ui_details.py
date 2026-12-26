"""GUI の「詳細設定」(開閉・変えた件数・初期値に戻す)。"""
import pytest


@pytest.fixture
def app():
    tkinter = pytest.importorskip("tkinter")
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import i18n
    from chozu.ui import App
    before = i18n.get_language()
    a = App()
    # 起動時の言語は OS で変わる(英語の Windows では英語)。日本語にそろえる
    a.language.set(i18n.language_name("ja"))
    a._on_language_change()
    a.update()
    yield a
    a.destroy()
    i18n.set_language(before)


def test_open_and_close(app):
    assert not app.frm_details.winfo_ismapped()
    app.btn_details.invoke()
    app.update()
    assert app.frm_details.winfo_ismapped()
    app.btn_details.invoke()
    app.update()
    assert not app.frm_details.winfo_ismapped()


def test_changed_count_shows_while_closed_and_resets(app):
    assert not app.lbl_changed.winfo_ismapped()
    app.debug_mode.set(True)
    app.clean_values.set(False)
    app.update()
    assert app.lbl_changed.winfo_ismapped()
    assert "初期値から 2件変更" in app.lbl_changed["text"]
    preview = app.preview_mode.get()
    app.btn_reset.invoke()
    app.update()
    assert not app.lbl_changed.winfo_ismapped()
    assert not app.debug_mode.get() and app.clean_values.get()
    assert app.preview_mode.get() == preview
    assert str(app.btn_reset["state"]) == "disabled"


@pytest.mark.parametrize("language", ["ja", "en"])
def test_settings_fit_in_initial_window(app, language):
    from chozu import i18n
    app.language.set(i18n.language_name(language))
    app._on_language_change()
    app.debug_mode.set(True)                # いちばん長い表示
    if not app.details_open:
        app.btn_details.invoke()
    app.update()
    right = app.winfo_rootx() + app.winfo_width()
    for w in (app.btn_details, app.btn_recent, app.lbl_changed, app.cmb_lang, app.btn_reset, app.cmb_preview,
              *app.frm_details.winfo_children()):
        assert w.winfo_rootx() + w.winfo_reqwidth() <= right
    assert app.details_open                 # 言語を替えても押せる状態
