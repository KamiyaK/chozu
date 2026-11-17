"""版番号のそろい方。リリース（.github/workflows/release.yml）は pyproject.toml の version でタグを付ける。
src/chozu/__init__.py の __version__ と違うと、`chozu --version` と違う版のタグができる。"""
from __future__ import annotations

import tomllib
from pathlib import Path

import pytest

import chozu

ROOT = Path(__file__).resolve().parent.parent


def test_package_version_matches_pyproject():
    p = ROOT / "pyproject.toml"
    if not p.exists():
        pytest.skip("リポジトリの外で実行している")
    assert chozu.__version__ == tomllib.loads(p.read_text(encoding="utf-8"))["project"]["version"]
