# -*- coding: utf-8 -*-
"""core.text_shape: 文字の種類だけで分ける(意味は推し量らない)。"""

import pytest

from chozu import core, scaffold


@pytest.mark.parametrize("text,shape", [
    ("", "blank"), ("  \u3000\t", "blank"),
    ("★", "symbol"), ("?", "symbol"), ("- - -", "symbol"), ("※", "symbol"),
    ("ー", "symbol"), ("( )", "symbol"),
    ("P-01", "value"), ("12.5", "value"), ("A-100", "value"),
    ("幅", "text"), ("φ", "text"), ("要確認", "text"), ("OK", "text"),
    ("1.寸法", "text"), ("Φ10", "text"),
])
def test_text_shape(text, shape):
    assert core.text_shape(text) == shape


def test_init_uses_the_same_judgement():
    for text in ("★", "P-01", "幅", ""):
        assert (scaffold.low_priority_reason(text) is None) == \
            (core.text_shape(text) == "text")
