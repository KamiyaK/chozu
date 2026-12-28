# -*- coding: utf-8 -*-
"""ダッシュボードの概要: NG と UNUSED の枠、割合、「必須のNGはありません」。"""
import pytest

from chozu import core, i18n

pytest.importorskip("tkinter")
from chozu import dashboard  # noqa: E402


def ng(kind, name="width", sheet="S1", pattern="幅", section="1.寸法"):
    return core.NgRecord(sheet, section, name, kind, pattern,
                         kind in ("NG1", "NG2"))


def cov(clean, total=4):
    return core.Coverage(total, clean, 10, 9, 0, 0, 0)


def unused(*values):
    return [ng("UNUSED", "", pattern=v) for v in values]


def test_pct_never_rounds_up_to_100():
    assert dashboard._pct(1999 / 2000) == "99.9%"
    assert dashboard._pct(1.0) == "100.0%"


def test_blank_values_get_one_name():
    before = i18n.get_language()
    i18n.set_language("ja")
    try:
        s = core.summarize_ngs(unused(" ", "\u3000", "-"))
        assert dashboard._unused_rows(s, 5) == [("(空白だけ)", 2), ("-", 1)]
    finally:
        i18n.set_language(before)


def test_share_is_left_out_when_the_name_is_ambiguous():
    recs = [ng("NG1", "a", "S1"), ng("NG2", "a", "S2"),
            ng("NG1", "b", "S1"), ng("NG1", "b", "S1", pattern="別")]
    assert dashboard._sheet_shares(recs, 4) == {"a": .5}


@pytest.fixture
def show():
    import tkinter
    try:
        root = tkinter.Tk()
    except tkinter.TclError:
        pytest.skip("表示環境がありません")
    before = i18n.get_language()
    i18n.set_language("ja")

    def make(ngs, coverage=None):
        d = dashboard.open_dashboard(root, ngs, coverage)
        root.update()
        return d

    yield make
    root.destroy()
    i18n.set_language(before)


def titles(d):
    return [w.cget("text") for w in d._body.winfo_children()
            if w.winfo_class() == "TLabelframe"]


def test_unused_is_not_mixed_with_ng(show):
    d = show([ng("NG2")] + unused("a", "b"), cov(3))
    assert "NG 1件" in titles(d)
    assert "UNUSED(拾っていないセル) 2件" in titles(d)
    assert not hasattr(d, "_all_clear")


def test_all_clear_only_when_nothing_required_failed(show):
    d = show([ng("NG11")] + unused("a"), cov(4))
    assert d._all_clear.winfo_exists()
    # 絞り込んで0件になっただけでは出さない
    d = show([ng("NG2")] + unused("a"), cov(3))
    d.filters._type_vars["NG2"].set(False)
    d.filters._changed()
    assert not hasattr(d, "_all_clear") and "NG 0件" in titles(d)
    # 1シートも処理していないときも出さない
    assert not hasattr(show(unused("a"), cov(0, 0)), "_all_clear")


def test_share_needs_the_number_of_sheets(show):
    recs = [ng("NG2")]
    d = show(recs, cov(3))
    assert d._item_notes(recs, [("width", 1)]) == {
        "width": "1件(シートの 25%)"}
    d.filters.sheet.set("S")
    assert d._item_notes(recs, [("width", 1)]) == {}
    d = show(recs)                       # 開いた NG.csv
    assert d._item_notes(recs, [("width", 1)]) == {}


def test_more_button_opens_the_rest(show):
    d = show(unused(*"abcdefgh"), cov(4))
    cv = next(w for w in d.btn_more.master.winfo_children()
              if w.winfo_class() == "Canvas")

    def bars():
        return sum(cv.type(i) == "rectangle" for i in cv.find_all())

    assert bars() == 5
    d.btn_more.invoke()
    assert bars() == 8
    d._render()                          # 絞り込み直しても開いたまま
    assert "5種類に戻す" == d.btn_more.cget("text")
    # 閉じていても、コピーには全部入る
    d.btn_more.invoke()
    assert sum(len(r) == 2 and r[0] in "abcdefgh" for r in d._copy) == 8


@pytest.mark.parametrize("lang", ["ja", "en"])
def test_filters_fit_the_first_window_width(show, lang):
    """表示件数が右にはみ出して隠れていた(英語では全部)。"""
    i18n.set_language(lang)
    d = show([ng(k) for k in ("NG1", "NG2", "NG11", "NG12")] + unused("a"), cov(3))
    for row in d.filters.winfo_children():
        assert row.winfo_reqwidth() <= row.winfo_width()
        for w in row.winfo_children():              # 入りきらない部品は出ないか縮む
            assert w.winfo_ismapped() and w.winfo_width() >= w.winfo_reqwidth(), w
    d.filters.top_n.set("50")                       # 動きは前と同じ
    assert d.filters.top() == 50
