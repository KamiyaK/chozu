# -*- coding: utf-8 -*-
"""色と印: 読みやすい濃さか、色が無くても区別できるか。"""
import re
from pathlib import Path

import pytest

from chozu import i18n, theme

SRC = Path(theme.__file__).parent


def _luminance(color):
    v = [int(color[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    v = [c / 12.92 if c <= .04045 else ((c + .055) / 1.055) ** 2.4 for c in v]
    return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]


@pytest.mark.parametrize("name", ["BAD", "WARN", "SAME", "GOOD", "NOTE"])
@pytest.mark.parametrize("back", ["#ffffff", "#f0f0f0"])
def test_text_colors_are_readable(name, back):
    a, b = _luminance(getattr(theme, name)), _luminance(back)
    assert (b + .05) / (a + .05) >= 4.5


def test_dashboard_has_no_colors_of_its_own():
    """色は theme.py の1か所で決める。"""
    src = (SRC / "dashboard.py").read_text(encoding="utf-8")
    assert re.findall(r"""["']#[0-9a-fA-F]{3,6}["']""", src) == []


@pytest.mark.parametrize("lang", ["ja", "en"])
def test_marks_differ(lang):
    before = i18n.get_language()
    i18n.set_language(lang)
    try:
        assert len({i18n.t(f"mark.{k}") for k in ("bad", "warn", "same")}) == 3
    finally:
        i18n.set_language(before)
