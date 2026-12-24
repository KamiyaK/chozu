# -*- coding: utf-8 -*-
"""chozu — GUI が覚えておく設定(tkinter に依存しない)

自分のPCのユーザーフォルダに、小さな JSON を1つ置くだけ。通信はしない。

覚えるもの: 詳細設定のチェック、表示言語、プレビューの種類、
            最近使った設定TOMLの場所(5件まで)。
覚えないもの: デバッグログ(調べものの間だけのもの)、出力先、ジョブ、帳票の
            ファイル名や中身。前の帳票の続きで処理してしまう事故を防ぐため。

読めない・壊れている・書けないときは、黙って初期値で動く。覚える機能の都合で
本来の仕事を止めない。
"""

from __future__ import annotations

import json
import os
import sys
import tempfile
from pathlib import Path

RECENT_MAX = 5

#: 保存先のファイルを変える環境変数(テストや、共用PCで分けたいとき)
ENV_PATH = "CHOZU_GUI_SETTINGS"


def settings_path() -> Path:
    override = os.environ.get(ENV_PATH)
    if override:
        return Path(override)
    if sys.platform == "win32":
        base = os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming"
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config"
    return Path(base) / "chozu" / "gui.json"


def load() -> dict:
    """覚えた設定。{"options": {名前: bool}, "language": str|None,
    "preview": str|None, "recent": [str, ...]}。

    形の合わない項目は捨てる(手で書き換えたものや、別の版のものでも動く)。
    """
    try:
        data = json.loads(settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError, RuntimeError):
        data = {}
    if not isinstance(data, dict):
        data = {}

    def pick(key, kind, default):
        value = data.get(key)
        return value if isinstance(value, kind) else default

    return {
        "options": {k: v for k, v in pick("options", dict, {}).items()
                    if isinstance(v, bool)},
        "language": pick("language", str, None),
        "preview": pick("preview", str, None),
        "recent": [p for p in pick("recent", list, [])
                   if isinstance(p, str) and p][:RECENT_MAX],
    }


def update(**changes) -> bool:
    """渡した項目だけを書き換える。書けたら True。

    書く直前に読み直すので、2つ開いた画面の片方が、もう片方の変更を消さない。
    別名で書いてから置き換えるので、途中で落ちても壊れたファイルは残らない。
    """
    tmp = None
    try:
        path = settings_path()
        data = {**load(), **changes}
        path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(dir=path.parent, prefix=".gui-",
                                   suffix=".tmp")
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        return True
    except (OSError, ValueError, RuntimeError):
        if tmp is not None:
            try:
                os.unlink(tmp)
            except OSError:
                pass
        return False


def _same(a: str, b: str) -> bool:
    return os.path.normcase(a) == os.path.normcase(b)


def add_recent(path: "str | Path") -> bool:
    """最近使った設定の先頭に入れる(同じものは1件にまとめる)。"""
    new = os.path.abspath(path)
    rest = [p for p in load()["recent"] if not _same(p, new)]
    return update(recent=[new, *rest][:RECENT_MAX])


def remove_recent(path: str) -> bool:
    return update(recent=[p for p in load()["recent"] if not _same(p, path)])


def clear_recent() -> bool:
    return update(recent=[])
