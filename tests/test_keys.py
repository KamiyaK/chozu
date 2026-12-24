"""画面のキー操作と、プレビュー作成の中止。"""
import shutil
import time
from pathlib import Path

import pytest

from chozu import core, preview

SAMPLE = Path("examples/realistic_sample.xlsx").resolve()
TOML = Path("examples/realistic_sample.toml").resolve()


# --- プレビューの中止(画面なし) ------------------------------------------

def test_sequential_preview_can_be_cancelled(tmp_path):
    seen = []
    with pytest.raises(core.Cancelled):
        preview.build_previews(
            SAMPLE, "SPEC", TOML, which="all", out_dir=tmp_path, workers=1,
            progress=lambda i, n, s: seen.append(s),
            should_cancel=lambda: len(seen) >= 2)
    assert len(list(tmp_path.glob("*.html"))) == 2


def _big_book(path, n):
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.load_workbook(SAMPLE)
    for i in range(n):
        wb.copy_worksheet(wb.worksheets[0]).title = f"S{i}"
    wb.save(path)


def test_parallel_preview_stops_without_finishing_chunks(tmp_path):
    book = tmp_path / "big.xlsx"
    _big_book(book, 400)
    out = tmp_path / "o"
    with pytest.raises(core.Cancelled):
        preview.build_previews(
            book, "SPEC", TOML, which="all", out_dir=out, workers=2,
            should_cancel=lambda: any(out.glob("*.html")))
    made = list(out.glob("*.html"))
    assert 0 < len(made) < 404
    # 書きかけは残らない
    assert all(p.read_text(encoding="utf-8").rstrip().endswith("</html>")
               for p in made)


def test_parallel_preview_still_completes(tmp_path):
    book = tmp_path / "big.xlsx"
    _big_book(book, 40)
    got = preview.build_previews(book, "SPEC", TOML, which="all",
                                 out_dir=tmp_path / "o", workers=2,
                                 should_cancel=lambda: False)
    assert len(got) == 44


# --- 画面 -----------------------------------------------------------------

@pytest.fixture
def app(tmp_path, monkeypatch):
    tkinter = pytest.importorskip("tkinter")
    try:
        tkinter.Tk().destroy()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    from chozu import i18n, ui
    before = i18n.get_language()
    # ログの受け取り口は1つだけ。前のテストの画面のものが残っていると届かない
    for h in [h for h in ui.logger.handlers
              if isinstance(h, ui.QueueLogHandler)]:
        ui.logger.removeHandler(h)
    a = ui.App()
    a.language.set(i18n.language_name("ja"))
    a._on_language_change()
    a.toml_path.set(str(TOML))
    a._reload_varieties()
    a.out_dir.set(str(tmp_path / "out"))
    a.update()
    yield a
    a.destroy()
    i18n.set_language(before)


def _press(widget, seq):
    widget.focus_force()
    widget.update()
    widget.event_generate(seq)
    widget.update()


def _add_job(app, path=SAMPLE):
    iid = app.tree.insert("", "end", values=(str(path), "SPEC", "SPEC", ""))
    app.jobs.append({"path": str(path), "profile": "SPEC", "tag": "SPEC",
                     "iid": iid})


def _finish(app):
    end = time.time() + 40
    while time.time() < end:
        app.update()
        if not app.worker.is_alive() and app.q.empty():
            app.update()
            return
        time.sleep(0.02)
    raise AssertionError("終わりません")


def test_main_f5_runs_and_escape_never_closes(app):
    _press(app, "<Escape>")
    assert app.winfo_exists() and app.worker is None
    _add_job(app)
    _press(app, "<F5>")
    assert app.worker is not None
    _finish(app)
    assert app.last_coverage is not None
    _press(app, "<Escape>")
    assert app.winfo_exists() and not app.cancel_event.is_set()


def test_main_escape_cancels_during_preview(app, tmp_path):
    """プレビュー中に止めても、CSV と結果は残る。"""
    from chozu.i18n import t
    book = tmp_path / "big.xlsx"
    _big_book(book, 400)
    _add_job(app, book)
    app.preview_mode.set(t("options.preview_all"))
    app._run()
    out = tmp_path / "out"
    end = time.time() + 40
    while not list(out.glob("preview/*.html")) and time.time() < end:
        app.update()
        time.sleep(0.01)
    _press(app, "<Escape>")
    _finish(app)
    assert app.cancel_event.is_set()
    assert len(list(out.glob("preview/*.html"))) < 404
    assert (out / "output_SPEC.csv").is_file()
    assert app.last_coverage is not None
    assert t("log.cancelled_after_csv") in app.txt_log.get("1.0", "end")


def test_open_key_adds_files(app, monkeypatch):
    from chozu import ui
    monkeypatch.setattr(ui.filedialog, "askopenfilenames",
                        lambda **k: [str(SAMPLE)])
    _press(app, "<Control-o>")
    _press(app, "<Control-O>")              # Caps Lock
    assert len(app.jobs) == 2


def test_help_lists_only_keys_of_that_window(app, monkeypatch):
    from chozu import dashboard, keys
    shown = []
    monkeypatch.setattr(keys.messagebox, "showinfo",
                        lambda title, msg, **k: shown.append(msg))
    _press(app, "<F1>")
    dash = dashboard.open_dashboard(app, [], None)
    _press(dash, "<F1>")
    assert "F5" in shown[0] and "Esc" in shown[0]
    assert "F5" not in shown[1] and "この画面を閉じる" in shown[1]
    dash.destroy()


def test_dashboard_keys(app):
    from chozu import dashboard
    res = core.run_extraction(SAMPLE, "SPEC", TOML, out_dir=app.out_dir.get(),
                              collect_stats=True)
    dash = dashboard.open_dashboard(app, res.ngs, res.coverage,
                                    stats=res.stats)
    dash.geometry("760x400")
    dash.update()
    top = dash._canvas.yview()[0]
    _press(dash, "<Next>")
    assert dash._canvas.yview()[0] > top
    _press(dash, "<Home>")
    assert dash._canvas.yview()[0] == 0.0
    _press(dash, "<End>")
    assert dash._canvas.yview()[1] == 1.0

    # 入力欄にいるあいだは横取りしない
    entry = next(w for f in dash.filters.winfo_children()
                 for w in (f, *f.winfo_children())
                 if w.winfo_class() == "TEntry")
    _press(entry, "<Home>")
    assert dash._canvas.yview()[1] == 1.0

    dash._nb.select(1)
    assert dash._scroll_target() is dash._rules_tv
    _press(dash, "<Escape>")
    assert not dash.winfo_exists() and app.winfo_exists()


def test_diff_and_log_are_readable_with_keys(app):
    from chozu import dashboard
    ngs = core.run_extraction(SAMPLE, "SPEC", TOML,
                              out_dir=app.out_dir.get()).ngs
    view = dashboard._DiffView(app, core.diff_ngs([], ngs))
    view.update()
    text = view._first_list
    _press(text, "<End>")
    assert text.yview()[1] == 1.0 and text.yview()[0] > 0
    _press(text, "<Home>")
    assert text.yview()[0] == 0.0
    _press(view, "<Escape>")
    assert not view.winfo_exists()


def test_draft_window_keys(app, tmp_path, monkeypatch):
    from chozu import draftwindow
    book = tmp_path / "a.xlsx"
    shutil.copy(SAMPLE, book)
    monkeypatch.setattr(draftwindow.filedialog, "askopenfilename",
                        lambda **k: str(book))
    app._open_draft()
    win = app.draft_window
    _press(win, "<F5>")                     # まだ押せない → 何も起きない
    assert not win._busy
    _press(win, "<Control-o>")
    end = time.time() + 20
    while not win.excel.get() and time.time() < end:
        app.update()
        time.sleep(0.02)
    assert win.excel.get() == str(book)
    _press(win, "<Escape>")
    assert not win.winfo_exists() and app.winfo_exists()


def test_to_tsv_keeps_rows_and_columns():
    pytest.importorskip("tkinter")
    from chozu.keys import to_tsv
    assert to_tsv([["a\tb", 1, None], [], ["c\nd", "50%"]]) == (
        "a b\t1\t\n\nc d\t50%")


def test_dashboard_copy_gives_full_text(app):
    from chozu import dashboard
    res = core.run_extraction(SAMPLE, "SPEC", TOML, out_dir=app.out_dir.get(),
                              collect_stats=True)
    dash = dashboard.open_dashboard(app, res.ngs, res.coverage,
                                    stats=res.stats)
    dash.update()
    _press(dash, "<Control-c>")
    overview = dash.clipboard_get()
    for label, n in core.summarize_ngs(res.ngs).top_items(20):
        assert f"{label}\t{n}" in overview

    dash._nb.select(1)
    _press(dash._rules_tv, "<Control-c>")
    lines = dash.clipboard_get().splitlines()
    assert len(lines) == 1 + len(res.stats.rule_list())
    pattern = max((r.pattern for r in res.stats.rule_list()), key=len)
    assert any(line.endswith("\t" + pattern) for line in lines)

    dash._nb.select(2)
    dash.update()
    dash.btn_copy.invoke()
    assert dash.clipboard_get() != overview

    # 入力欄の Ctrl+C は、選んだ文字のコピーのまま
    dash._nb.select(0)
    entry = next(w for f in dash.filters.winfo_children()
                 for w in (f, *f.winfo_children())
                 if w.winfo_class() == "TEntry")
    entry.insert(0, "abc")
    entry.selection_range(0, "end")
    _press(entry, "<Control-c>")
    assert dash.clipboard_get() == "abc"


def test_dashboard_copy_with_nothing_to_copy(app):
    from chozu import dashboard
    dash = dashboard.open_dashboard(app, [], None, stats=None)
    dash.update()
    dash._nb.select(1)
    dash.clipboard_clear()
    dash.clipboard_append("前のもの")
    dash.btn_copy.invoke()
    assert dash.clipboard_get() == "前のもの"


def test_diff_copy(app):
    from chozu import dashboard
    ngs = core.run_extraction(SAMPLE, "SPEC", TOML,
                              out_dir=app.out_dir.get()).ngs
    view = dashboard._DiffView(app, core.diff_ngs([], ngs))
    view.update()
    text = view._first_list
    _press(text, "<Control-c>")          # 何も選んでいない → 一覧をコピー
    copied = view.clipboard_get()
    assert all(n.name in copied and n.sheet in copied for n in ngs)

    text.tag_add("sel", "1.0", "1.4")    # 選んでいる → その文字だけ
    _press(text, "<Control-c>")
    assert view.clipboard_get() == text.get("1.0", "1.4")
