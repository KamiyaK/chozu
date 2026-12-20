"""preview --format sources(取得元セルの表)。"""
from chozu.preview import source_value_text, sources_rows


def test_value_is_not_tidied():
    assert source_value_text("\tP-01 |\u3000") == "「\\tP-01 \\|\\u3000」"
    assert source_value_text("a\\b\nc") == "「a\\\\b\\nc」"
    assert source_value_text(None) == ""


def test_rows():
    rec = {"sheet": "S|1", "rules": [
        {"name": "a", "value": " x ", "ng": None, "notices": [],
         "target_cells": [{"a1": "C2"}], "chosen": {"a1": "A2"}},
        {"name": "b", "value": None, "ng": "NG1", "notices": [],
         "target_cells": [], "chosen": None},
        {"name": "c", "value": "1/2", "ng": None,
         "notices": [{"kind": "range-truncated"}],
         "target_cells": [{"a1": "A12"}, {"a1": "A13"}], "chosen": {"a1": "A11"}},
    ]}
    assert sources_rows([rec]) == [
        ["S\\|1", "a", "「 x 」", "C2", "A2", "OK"],
        ["S\\|1", "b", "", "", "", "NG1"],
        ["S\\|1", "c", "「1/2」", "A12, A13", "A11", "range-truncated"],
    ]


def test_cli(tmp_path):
    from chozu.preview import main
    out = tmp_path / "s.md"
    assert main(["examples/realistic_sample.xlsx", "SPEC", "--toml",
                 "examples/realistic_sample.toml", "--sheet", "仕様_B202",
                 "--format", "sources", "-o", str(out)]) == 0
    text = out.read_text(encoding="utf-8")
    assert text.startswith("| ")
    assert "\\u3000" in text and "range-truncated" in text
