# -*- coding: utf-8 -*-
"""chozu agent-guide — エージェント向けリファレンスを表示する

AGENT_REFERENCE.md をパッケージに同梱し、**入っている版と一致する説明書**を
その場で取り出せるようにする。閉じた環境(社内・オフライン)ではリポジトリの
docs/ を見られないことがあり、別の版の説明書を読むと、無いオプションや
違うJSONのキーを前提に動いてしまう。

    chozu agent-guide              全文
    chozu agent-guide --toc        章の一覧
    chozu agent-guide --section 6  6章だけ(読む量を減らす)
    chozu agent-guide --path       ファイルの場所

原本は docs/AGENT_REFERENCE.md。同梱する写し(このパッケージ内の同名
ファイル)と内容が一致することはテストで保証している。
"""

from __future__ import annotations

import argparse
import re
import sys
from importlib import resources
from pathlib import Path

from chozu import core
from chozu.i18n import tr

#: 同梱しているファイル名。
FILENAME = "AGENT_REFERENCE.md"

_H2_RE = re.compile(r"^## (?P<title>(?P<num>\d+)\. .*)$", re.M)


def path() -> Path:
    """同梱しているリファレンスの場所。"""
    return Path(str(resources.files("chozu").joinpath(FILENAME)))


def text() -> str:
    """リファレンスの全文。"""
    try:
        return resources.files("chozu").joinpath(FILENAME).read_text(
            encoding="utf-8")
    except OSError as e:
        raise core.ChozuError(
            tr("同梱のリファレンス({FILENAME})を読めません: {e}", FILENAME=FILENAME, e=e)) from e


def toc(doc: "str | None" = None) -> "list[tuple[int, str]]":
    """章の一覧 [(番号, 見出し), ...]。"""
    doc = text() if doc is None else doc
    return [(int(m.group("num")), m.group("title"))
            for m in _H2_RE.finditer(doc)]


def section(number: int, doc: "str | None" = None) -> str:
    """指定した章(## N. …)だけを返す。"""
    doc = text() if doc is None else doc
    marks = list(_H2_RE.finditer(doc))
    for i, m in enumerate(marks):
        if int(m.group("num")) == number:
            end = marks[i + 1].start() if i + 1 < len(marks) else len(doc)
            body = doc[m.start():end].rstrip()
            # 章の区切り線(---)は次の章の前置きなので落とす
            return re.sub(r"\n+---$", "", body) + "\n"
    have = ", ".join(str(n) for n, _ in toc(doc))
    raise core.ChozuError(tr("{number}章はありません(在るのは: {have})", number=number, have=have))


def _write(out: str) -> None:
    """標準出力へ UTF-8 固定で書く(JSON出力と同じ理由)。"""
    buffer = getattr(sys.stdout, "buffer", None)
    if buffer is None:
        sys.stdout.write(out)
        return
    sys.stdout.flush()
    buffer.write(out.encode("utf-8"))
    buffer.flush()


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="chozu agent-guide",
        description=tr("エージェント向けリファレンス(入っている版のもの)を表示"))
    ap.add_argument("--toc", action="store_true", help=tr("章の一覧だけを出す"))
    ap.add_argument("--section", type=int, default=None, metavar="N",
                    help=tr("N章だけを出す"))
    ap.add_argument("--path", action="store_true",
                    help=tr("ファイルの場所を出す"))
    args = ap.parse_args(argv)

    if args.path:
        _write(f"{path()}\n")
    elif args.toc:
        _write("".join(f"{title}\n" for _n, title in toc()))
    elif args.section is not None:
        _write(section(args.section))
    else:
        _write(text())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
