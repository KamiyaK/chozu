# -*- coding: utf-8 -*-
"""PyPI の classifiers に書く Python の版は、CI で確かめている版と一致させる。"""

import re
import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def test_python_versions_match_ci():
    meta = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    classified = {c.rsplit("::", 1)[1].strip() for c in meta["project"]["classifiers"]
                  if re.fullmatch(r"Programming Language :: Python :: 3\.\d+", c)}
    ci = (ROOT / ".github" / "workflows" / "test.yml").read_text(encoding="utf-8")
    m = re.search(r'python-version:\s*\[([^\]]*)\]', ci)
    tested = set(re.findall(r'"(3\.\d+)"', m.group(1)))
    assert classified == tested


def test_gui_is_announced_to_machines():
    """tkinter は依存の一覧に出ないので、GUI があることは自分で書かないと伝わらない。"""
    root = Path(__file__).resolve().parents[1]
    project = tomllib.loads(
        (root / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    assert "GUI" in project["description"] and "gui" in project["keywords"]
    assert "Environment :: Win32 (MS Windows)" in project["classifiers"]
    for name in ("README.md", "README.en.md"):
        head = (root / name).read_text(encoding="utf-8").split("\n## ")[0]
        assert "chozu ui" in head and "GUI" in head, name
