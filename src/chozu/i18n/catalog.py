# -*- coding: utf-8 -*-
"""chozu.i18n.catalog — locales/*.toml の読み込みとフラット化。

翻訳者は locales/<lang>.toml だけを編集すればよい(Pythonコード不要)。
セクション([app] 等)はキーの名前空間になる: [app] title = "..." は
"app.title" というキーで引く。

読み込みは初回のみで、以降はプロセス内でキャッシュされる
(シート数が多いプレビュー生成でもファイルI/Oは1回だけ)。
"""

from __future__ import annotations

import tomllib
from functools import lru_cache
from pathlib import Path

_LOCALES_DIR = Path(__file__).parent / "locales"


def _flatten(d: dict, prefix: str = "") -> dict[str, str]:
    out: dict[str, str] = {}
    for k, v in d.items():
        key = f"{prefix}.{k}" if prefix else k
        if isinstance(v, dict):
            out.update(_flatten(v, key))
        else:
            out[key] = v
    return out


@lru_cache(maxsize=None)
def load_catalog(lang: str) -> dict[str, str]:
    """<lang>.toml を読み、フラットな {"panel.browse": "参照..."} 形式で返す。

    プロセス内で1度だけディスクを読む(lru_cacheでキャッシュ)。
    """
    path = _LOCALES_DIR / f"{lang}.toml"
    if not path.exists():
        from chozu.i18n import tr      # 循環importを避けて遅延
        raise KeyError(
            tr("未対応の言語 {lang!r} (使えるのは: {v})",
               lang=lang,
               v=', '.join(available_locales())))
    with open(path, "rb") as f:
        nested = tomllib.load(f)
    return _flatten(nested)


_MESSAGES_DIR = Path(__file__).parent / "messages"


@lru_cache(maxsize=None)
def load_messages(lang: str) -> dict[str, str]:
    """messages/<lang>.toml を読み、{日本語の原文: 訳文} の辞書で返す。

    ログ・エラー・ヘルプの文言は、日本語の原文そのものをキーにする
    (gettext と同じ方式)。原文はコードの中にそのまま残るので、読むときも
    直すときもキーを引き直す必要がない。ファイルが無い言語は空の辞書
    (= すべて日本語のまま表示)。

    書式::

        [[m]]
        ja = "設定ファイルが見つかりません: {toml_path}"
        text = "Config file not found: {toml_path}"
    """
    path = _MESSAGES_DIR / f"{lang}.toml"
    if not path.exists():
        return {}
    with open(path, "rb") as f:
        data = tomllib.load(f)
    return {e["ja"]: e["text"] for e in data.get("m", [])
            if e.get("ja") and e.get("text")}


def available_locales() -> list[str]:
    """locales/ にある .toml から利用可能な言語コード一覧を得る。"""
    return sorted(p.stem for p in _LOCALES_DIR.glob("*.toml"))
