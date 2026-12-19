# -*- coding: utf-8 -*-
"""chozu formats の日付・時刻の例を、抽出と同じ値で出す。"""

import openpyxl
import pytest
from openpyxl import Workbook

from chozu import formats

CASES = [  # (値, 書式, current, notice)
    (46113, "yyyy/mm/dd", "2026-04-01", None),
    (46113.5, "yyyy/mm/dd hh:mm", "2026-04-01 12:00:00", None),
    (0.5, "h:mm:ss", "12:00:00", None),
    (46113.5, "[h]:mm:ss", "46113 days, 12:00:00", None),
    (46113, '[$-ja-JP]ggge"年"m"月"d"日"', "2026-04-01", None),
    (60, "yyyy/m/d", "1900-02-28", "date-serial-1900"),
    (-5, "yy/mm/dd", "00:00:00", "date-unconvertible"),
]


def _book(path, epoch=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "日付"
    for i, (v, f, _c, _n) in enumerate(CASES, 1):
        ws.cell(i, 2, v).number_format = f
    if epoch is not None:
        wb.epoch = epoch
    wb.save(path)
    return path


def _rows(path):
    return {r["format"]: r for r in formats.survey_workbook(path).rows()}


@pytest.mark.parametrize("v,fmt,current,notice", CASES)
def test_current_matches_extraction(tmp_path, v, fmt, current, notice):
    r = _rows(_book(tmp_path / "d.xlsx"))[fmt]
    assert r["raw"] == [str(v)]                 # raw はシリアル値のまま
    assert r["samples"] == [v]
    assert r["current"] == [current]
    assert r["notices"] == [notice]
    assert r["changes"] is True


def test_1904_date_system(tmp_path):
    path = _book(tmp_path / "d1904.xlsx",
                 epoch=openpyxl.utils.datetime.CALENDAR_MAC_1904)
    assert _rows(path)["yyyy/mm/dd"]["current"] == ["2030-04-02"]


def test_number_formats_have_no_notices(tmp_path):
    wb = Workbook()
    wb.active["A1"] = 35
    wb.active["A1"].number_format = '0"mm"'
    wb.save(tmp_path / "n.xlsx")
    r = _rows(tmp_path / "n.xlsx")['0"mm"']
    assert r["current"] == ["35mm"] and r["notices"] == [None]


def test_text_report_shows_reason(tmp_path):
    rep = formats.summarize([formats.survey_workbook(_book(tmp_path / "d.xlsx"))])
    text = formats.render_text(rep)
    assert "'46113' → '2026-04-01'" in text
    assert "[date-unconvertible]" in text


def test_1904_book_has_no_serial_1900_notice(tmp_path):
    path = _book(tmp_path / "d1904b.xlsx",
                 epoch=openpyxl.utils.datetime.CALENDAR_MAC_1904)
    assert _rows(path)["yyyy/m/d"]["notices"] == [None]
