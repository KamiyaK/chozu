"""出力を渡したときに、余分なことが伝わらないこと。"""
import json
import shutil
from pathlib import Path

import pytest

from chozu import core

EX = Path(__file__).resolve().parents[1] / "examples"


@pytest.fixture
def work(tmp_path, monkeypatch):
    d = tmp_path / "山田太郎" / "案件X"
    d.mkdir(parents=True)
    for n in ("realistic_sample.xlsx", "realistic_sample.toml"):
        shutil.copy(EX / n, d)
    monkeypatch.chdir(d)
    return d


def test_outputs_do_not_contain_the_config_folder(work):
    from chozu import cli
    x, t = str(work / "realistic_sample.xlsx"), str(work / "realistic_sample.toml")
    o = str(work / "o")
    assert cli.main(["extract", x, "SPEC", "--toml", t, "--out-dir", o]) in (0, None)
    assert cli.main(["extract", x, "SPEC", "--toml", t, "--out-dir", o, "--merge"]) in (0, None)
    assert cli.main(["preview", x, "SPEC", "--toml", t, "-o", o + "/p.html"]) in (0, None)
    assert cli.main(["preview", x, "SPEC", "--toml", t, "--format", "jsonl", "-o", o + "/t.jsonl"]) in (0, None)
    files = [p for p in Path(o).iterdir() if p.is_file()]
    assert len(files) >= 6
    for p in files:
        text = p.read_text(encoding="utf-8-sig")
        assert "山田太郎" not in text and "案件X" not in text, p.name
    rec = json.loads((work / "o" / "t.jsonl").read_text(encoding="utf-8").splitlines()[0])
    stamp = core.ConfigStamp.of(t)
    assert rec["config"]["path"] == "realistic_sample.toml" and rec["config"]["digest"] == stamp.digest
    ng = next(p for p in files if p.name.endswith("SPEC_ng.csv")).read_text(encoding="utf-8-sig")
    assert "realistic_sample.toml" in ng.splitlines()[0] and stamp.digest in ng.splitlines()[0]
    assert str(work) in stamp.oneline()                    # 手元のログには、今までどおり場所を出す


def test_gitignore_only_in_an_out_folder_we_created(tmp_path):
    core.make_out_dir(tmp_path / "a" / "out")
    assert "\n*\n" in (tmp_path / "a" / "out" / ".gitignore").read_text(encoding="utf-8")
    core.make_out_dir(tmp_path / "b" / "out" / "preview")
    assert (tmp_path / "b" / "out" / ".gitignore").exists()
    (tmp_path / "c" / "out").mkdir(parents=True)
    core.make_out_dir(tmp_path / "c" / "out")
    core.make_out_dir(tmp_path / "結果")
    assert not (tmp_path / "c" / "out" / ".gitignore").exists() and not (tmp_path / "結果" / ".gitignore").exists()
