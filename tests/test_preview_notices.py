# -*- coding: utf-8 -*-
"""プレビューHTMLへの値の申告(ValueNotice)表示と --notices の絞り込み。"""

import datetime

import pytest
from openpyxl import Workbook

from chozu import core, preview

TOML = '''[ini]
schema_version = 4
[T]
section_headers = [["1.仕様", 1]]
rules = [[], [
  { mark = "納期", at = [0, 1], name = "due", mode = "date" },
  { mark = "検査日", at = [0, 1], name = "inspected", mode = "date", required = true },
  { mark = "発行日", at = [0, 1], name = "issued", mode = "date" },
]]
'''


@pytest.fixture()
def book(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "S1"
    ws["A1"] = "1.仕様"
    ws["B3"], ws["C3"] = "納期", 46113
    ws["B4"], ws["C4"] = "検査日", True
    ws["B5"], ws["C5"] = "発行日", datetime.date(2026, 3, 15)
    ws2 = wb.create_sheet("S2")
    ws2["A1"] = "1.仕様"
    ws2["B3"], ws2["C3"] = "納期", datetime.date(2026, 1, 1)
    xlsx = tmp_path / "b.xlsx"
    wb.save(xlsx)
    toml = tmp_path / "c.toml"
    toml.write_text(TOML, encoding="utf-8")
    return xlsx, toml


def _html(xlsx, toml, sheet, lang="ja"):
    prof = core.load_profile(toml, "T")
    reader = core.WorkbookReader(xlsx, need_formats=False, normalizer=prof.normalizer)
    index, trace = preview.trace_sheet(reader, prof, sheet)
    return trace, preview.render_preview(index, trace, prof, lang=lang)


def test_notice_cells_marked(book):
    trace, html = _html(*book, "S1")
    assert trace.has_notices
    assert html.count('data-nk="') == 2
    assert 'data-nk="0:date-from-number"' in html
    assert 'data-nk="1:date-bool"' in html
    assert "46113 → 2026-04-01" in html
    assert "(空)" in html                        # 空にした値は「空」と分かる
    assert '申告: <span class="ntc">2</span>' in html
    assert "date-from-number ×1" in html and "date-bool ×1" in html
    assert "nx(event,0,'date-from-number')" in html
    # 既存の色(NG2 の赤)は残る
    assert 'class="nt x' in html or 'class="nt u x' in html


def test_no_notice_ui_when_none(book):
    trace, html = _html(*book, "S2")
    assert not trace.has_notices
    assert 'data-nk="' not in html
    assert 'class="ntc"' not in html


def test_english_descriptions(book):
    _trace, html = _html(*book, "S1", lang="en")
    assert "(empty)" in html
    assert "TRUE/FALSE cannot be a date" in html


def test_visible_whitespace():
    assert preview._visible("a\tb\u3000c\n") == "a\\tb\\u3000c\\n"


def test_every_notice_kind_has_description():
    for lang in ("ja", "en"):
        for kind in core.NOTICE_KINDS:
            assert preview._notice_desc(kind, lang), (lang, kind)


def test_notices_selection(book, tmp_path):
    xlsx, toml = book
    recs = preview.collect_traces(xlsx, "T", toml, which="notices")
    assert [r["sheet"] for r in recs] == ["S1"]
    out = preview.build_previews(xlsx, "T", toml, which="notices",
                                 out_dir=tmp_path / "o", workers=1)
    assert [p.name if hasattr(p, "name") else str(p).rsplit("/", 1)[-1]
            for p in out] == ["preview_T_S1.html"]


def test_cli_notices_flag(book, tmp_path):
    xlsx, toml = book
    assert preview.main([str(xlsx), "T", "--toml", str(toml), "--notices",
                         "--out-dir", str(tmp_path / "o")]) == 0
    assert sorted(p.name for p in (tmp_path / "o").iterdir()) == ["preview_T_S1.html"]


def test_result_lists_notice_sheets(book, tmp_path):
    """GUI の「値の申告」プレビューは、抽出結果のシート一覧から対象を決める。"""
    xlsx, toml = book
    res = core.run_extraction(xlsx, "T", toml, out_dir=tmp_path / "out")
    assert res.notice_sheets == ["S1"]


def test_ui_preview_key_includes_notices():
    from chozu.i18n import t
    assert t("options.preview_notices", lang="ja") != "options.preview_notices"
    assert t("options.preview_notices", lang="en") == "Value notices"


@pytest.mark.parametrize("v,s", [(True, "TRUE"), (False, "FALSE"), (1.0, "1"),
                                 ("TRUE", "TRUE"), ("True", "True")])
def test_to_text_bool_matches_excel(v, s):
    """真偽値セルは Excel の表示どおり。文字列セルは書かれたとおり。"""
    assert core.to_text(v) == s


def test_bool_notice_shows_excel_spelling(book):
    _trace, html = _html(*book, "S1")
    assert "TRUE → (空)" in html
