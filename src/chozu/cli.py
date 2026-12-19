# -*- coding: utf-8 -*-
"""chozu コマンドラインエントリポイント。

pip install 後は `chozu` コマンドとして使える:

    chozu extract 基準書.xlsx SPEC --toml 設定.toml
    chozu preview 基準書.xlsx SPEC --ng
    chozu check   設定.toml
    chozu dump    基準書.xlsx --sheet 1枚目
    chozu try     基準書.xlsx SPEC --rule '{ mark = "外径$", at = [0, 2] }'
    chozu diff    旧_ng.csv 新_ng.csv
    chozu fmt     設定.toml --diff
    chozu ui
    chozu --version
"""

from __future__ import annotations

import sys

import chozu
from chozu.i18n import tr


def main(argv: list[str] | None = None) -> int:
    """CLIの入口。

    設定ミス等の想定内のエラー(ChozuError)は、利用者にとって意味のない
    トレースバックではなくメッセージだけを表示して 1 を返す。想定外の例外は
    そのまま送出して原因を追えるようにする。
    """
    try:
        return _dispatch(argv)
    except (chozu.ChozuError, OSError) as e:
        # OSError: 出力先がExcelで開かれている・フォルダである・権限が無い
        # など、利用者の環境に原因がある失敗。内部の不具合ではないので、
        # 設定ミスと同じくメッセージだけを表示する。
        message = str(e)
        if isinstance(e, OSError):
            message = tr("ファイルを読み書きできません: {message}", message=message)
        if isinstance(e, PermissionError):
            message += (tr("\n(出力先のファイルをExcel等で開いている場合は閉じてから実行してください)"))
        print(tr("エラー: {message}", message=message), file=sys.stderr)
        if _wants_json(sys.argv[1:] if argv is None else argv):
            # JSONを頼んだ呼び出し側は標準出力をJSONとして読む。何も出さ
            # ないと「空の出力」になり、失敗の理由を取り出せない。
            from chozu import trace_json
            trace_json.print_json({
                "schema": trace_json.SCHEMA_VERSION, "kind": "error",
                "error_type": type(e).__name__, "message": message})
        return 1


def _wants_json(argv) -> bool:
    """--format json / --format=json が指定されているか。"""
    argv = list(argv)
    for i, a in enumerate(argv):
        if a == "--format=json":
            return True
        if a == "--format" and argv[i + 1:i + 2] == ["json"]:
            return True
    return False


#: --lang を自分の引数として持つコマンド(出力の言語にも使う)。
_OWN_LANG = ("extract", "preview")


def _dispatch(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    from chozu import i18n
    i18n.set_language(i18n.resolve_cli_language(argv))
    if not argv or argv[0] not in _OWN_LANG:
        argv = _strip_lang(argv)

    if argv and argv[0] in ("--version", "-V"):
        print(f"chozu {chozu.__version__}")
        return 0

    usage = tr(
        "使い方: chozu <コマンド> [引数...]\n"
        "  extract  Excelを抽出してCSV出力   (chozu extract 入力.xlsx SPEC ...)\n"
        "  preview  抽出プレビューHTMLを生成 (chozu preview 入力.xlsx SPEC ...)\n"
        "  check    設定TOMLを検証\n"
        "  dump     シートをchozuが見ているとおりに書き出す(JSONL)\n"
        "  try      ルール1本を設定に入れずに全シートで試す\n"
        "  diff     2つの _ng.csv を比べる(改善・悪化)\n"
        "  formats  帳票の表示形式を調査(診断)\n"
        "  init     帳票から設定TOMLの雛形を生成\n"
        "  fmt      設定TOMLをtaploで整形\n"
        "  ui       GUIを起動\n"
        "  agent-guide  エージェント向けリファレンスを表示\n"
        "  report   Issue に貼る報告を出す(値・名前は出さない)\n"
        "  --version バージョン表示\n"
        "各コマンドの詳細: chozu <コマンド> --help\n"
        "メッセージの言語: --lang ja/en または環境変数 CHOZU_LANG")

    if not argv or argv[0] in ("-h", "--help"):
        print(usage)
        return 0

    cmd, rest = argv[0], argv[1:]
    if cmd == "extract":
        from chozu import core
        return core.main(rest)
    if cmd == "preview":
        from chozu import preview
        return preview.main(rest)
    if cmd == "init":
        from chozu import scaffold
        return scaffold.main(rest)
    if cmd == "formats":
        from chozu import formats
        return formats.main(rest)
    if cmd == "dump":
        from chozu import dump
        return dump.main(rest)
    if cmd == "try":
        from chozu import trial
        return trial.main(rest)
    if cmd == "diff":
        from chozu import ngdiff
        return ngdiff.main(rest)
    if cmd == "report":
        from chozu import report
        return report.main(rest)
    if cmd == "agent-guide":
        from chozu import guide
        return guide.main(rest)
    if cmd in ("check", "fmt"):
        from chozu import check
        return check.main([cmd] + rest)
    if cmd == "ui":
        from chozu import ui  # tkinterはここで初めてimport
        ui.main()
        return 0

    print(tr("不明なコマンド: {cmd}\n\n{usage}", cmd=cmd, usage=usage), file=sys.stderr)
    return 2


def _strip_lang(argv: list[str]) -> list[str]:
    """--lang X / --lang=X を取り除く(メッセージの言語は決定済み)。

    どのコマンドでも --lang でメッセージの言語を選べるようにする。
    extract / preview 以外は自分では --lang を受け取らないので、ここで外す。
    """
    out, skip = [], False
    for a in argv:
        if skip:
            skip = False
            continue
        if a == "--lang":
            skip = True
            continue
        if a.startswith("--lang="):
            continue
        out.append(a)
    return out


def _entry() -> int:
    """`head` 等でパイプが閉じられた場合に静かに終了する。"""
    try:
        return main()
    except BrokenPipeError:
        return 0


if __name__ == "__main__":
    raise SystemExit(_entry())
