# -*- coding: utf-8 -*-
"""AI に頼むときの依頼文(日本語版・英語版)の中身がずれていないか。

文の中身は比べられないので、見出しの数と、欄・手順・返却物の数だけを比べる。
"""

import re
from pathlib import Path

DOCS = Path(__file__).resolve().parents[1] / "docs"


def _shape(path: Path) -> list:
    shape, sec = [], None
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            sec = [line.split(" ", 1)[0], 0, 0, 0]
            shape.append(sec)
        elif sec is None:
            continue
        elif re.match(r"- ", line):
            sec[1] += 1               # 欄
        elif re.match(r"\d+\. ", line):
            sec[2] += 1               # 手順
        elif re.match(r"   - ", line):
            sec[3] += 1               # 手順の中の箇条
    return shape


def test_templates_have_same_shape():
    ja = _shape(DOCS / "ai_request_template.md")
    en = _shape(DOCS / "ai_request_template.en.md")
    assert ja == en
    assert len(ja) == 3


def test_readmes_link_their_template():
    root = DOCS.parent
    assert "docs/ai_request_template.md" in (root / "README.md").read_text(encoding="utf-8")
    assert "docs/ai_request_template.en.md" in (root / "README.en.md").read_text(encoding="utf-8")
