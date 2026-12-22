"""chozu init の項目名(ラベルの文字から付ける)。"""
import csv
import re
from pathlib import Path

import pytest

from chozu import core, scaffold
from chozu.check import check_messages


@pytest.mark.parametrize("label, name", [
    ("発行日", "発行日"),
    ("品  番", "品番"),
    ("品\u3000番\n", "品番"),
    ("備考:", "備考"),
    ("備考:", "備考"),
    ("Part  No.", "Part No."),
    ("部品 No", "部品No"),
    ("★", None),
    ("- - -", None),
    ("P-01", None),
    ("", None),
])
def test_name_from_label(label, name):
    assert scaffold.name_from_label(label) == name


def test_long_label_is_cut():
    assert scaffold.name_from_label("あ" * 50) == "あ" * 30


def test_names_never_collide():
    n = scaffold._Namer(["品番"])
    assert [n(x) for x in ("備考", "備考_2", "備考", "備考", "品番")] == [
        "備考", "備考_2", "備考_3", "備考_4", "品番_2"]
    assert [n(x) for x in ("★", "?")] == ["field_01", "field_02"]
    # chozu が CSV に自分で付ける列とは重ねない
    assert n("シート名") == "シート名_2"
    assert n("元ファイル") == "元ファイル_2"


@pytest.mark.parametrize("book", ["sample", "realistic_sample"])
def test_draft_columns_are_labels(tmp_path, book):
    xlsx, toml = Path(f"examples/{book}.xlsx"), tmp_path / "d.toml"
    res = scaffold.make_draft(xlsx, toml)
    names = [r.name for r in res.rules]
    assert len(names) == len(set(names))
    for r in res.rules:
        assert bool(re.fullmatch(r"field_\d\d", r.name)) == bool(r.low_priority)
    assert not [m for m in check_messages(toml) if m[0] == "ERROR"]
    from chozu.cli import main
    assert main(["extract", str(xlsx), "NEW", "--toml", str(toml),
                 "--out-dir", str(tmp_path)]) in (0, None)
    with open(tmp_path / "output_NEW.csv", encoding="utf-8-sig") as f:
        head = next(csv.reader(f))
    want = [r.name for r in res.rules if not r.low_priority]
    assert [h for h in head if h in want] == want
