# -*- coding: utf-8 -*-
"""chozu.i18n — UI・生成物の表示言語

文言はこのパッケージ内 locales/*.toml で管理する(Pythonコードを触らずに
翻訳・追加ができる)。UIウィジェットの言語切り替えと、core/preview が
生成する固定文言(NGレポートの見出し、プレビューの凡例など)の両方に使う。

    from chozu.i18n import t
    t("panel.browse")            # "参照..." / "Browse..."
    t("status.done", n=3)        # "完了 (NG 3件)" / "Done (3 NG)"

UIの既定表示言語は set_language() で切り替える。CSV/プレビューの出力言語は
これとは独立に、extract_workbook 等の lang 引数で個別に指定できる
(UIは英語で使うが、共有するCSVは日本語のまま、という運用に対応するため)。

注意: ここで多言語化するのは chozu 自身が生成する固定文言のみ。
CSVの列名(output_columns)やプロファイル名など、TOMLでユーザーが指定した
文字列は対象外 ―― ユーザーの帳票の言語そのものなので、chozuが翻訳しては
いけない。この境界については USER_GUIDE を参照。

セル値の正規化戦略(全角/半角の扱いなど)は、UIの表示言語ではなく帳票の
言語に対応するものなので、ここではなく chozu.text_normalize にある。
"""

from __future__ import annotations

import locale as _locale
import os as _os

from chozu.i18n.catalog import available_locales, load_catalog, load_messages


def _env_language() -> str | None:
    """環境変数 CHOZU_LANG で指定された言語(未指定・未対応なら None)。"""
    code = (_os.environ.get("CHOZU_LANG") or "").strip().lower()
    return code if code and code in available_locales() else None


_current = _env_language() or "ja"


def available_languages() -> list[str]:
    """利用可能な言語コード一覧(locales/*.toml から自動検出)。"""
    return available_locales()


#: 言語コード → 表示名(同梱ロケールの既定値)。
#: 追加のロケールは自分の .toml に [meta] language_name = "..." と書けば
#: ここを触らずに表示名を名乗れる ―― language_name() を参照。
LANGUAGE_NAMES = {"ja": "日本語", "en": "English"}


def language_name(code: str) -> str:
    """言語コードの表示名(言語選択メニュー用)。

    優先順位は次のとおりで、どれも無ければコードをそのまま表示する。
      1. そのロケールの [meta] language_name
      2. LANGUAGE_NAMES(同梱言語の既定)
      3. 言語コードそのもの
    locales/ に .toml を置くだけで言語を追加できるようにするため、
    未知のコードでも例外にしない(以前は KeyError でUIが起動できなかった)。
    """
    try:
        name = load_catalog(code).get("meta.language_name")
    except KeyError:
        name = None
    return name or LANGUAGE_NAMES.get(code) or code


def language_code_of(name: str) -> str | None:
    """表示名から言語コードを逆引きする(見つからなければ None)。"""
    for code in available_languages():
        if language_name(code) == name:
            return code
    return None


def get_language() -> str:
    return _current


def set_language(lang: str) -> None:
    """既定の表示言語を切り替える。locales/<lang>.toml が必要。"""
    global _current
    load_catalog(lang)          # 存在確認を兼ねる(未対応なら KeyError)
    _current = lang


def t(key: str, lang: str | None = None, **kwargs) -> str:
    """文言を取得する。

    Args:
        key:  "panel.browse" のようなドット区切りキー。
        lang: 明示指定すればその言語で(既定は set_language() で設定した
              現在の言語)。CSV/プレビュー出力を表示言語と独立に多言語化
              する際に使う。
        kwargs: {n} のようなプレースホルダの埋め込み値。

    未定義キーは日本語版へフォールバックし、それも無ければキー名を
    そのまま返す(表示が完全に消えるより、キー名が見える方が気づける)。
    """
    lang = lang or _current
    cat = load_catalog(lang)
    text = cat.get(key)
    if text is None and lang != "ja":
        text = load_catalog("ja").get(key)
    text = text if text is not None else key
    return text.format(**kwargs) if kwargs else text


def tr(msgid: str, *args, **kwargs) -> str:
    """ログ・エラー・ヘルプの文言を、現在の言語で返す。

    msgid は日本語の原文(gettext 方式)。日本語以外のときは
    messages/<lang>.toml の訳を使い、訳が無ければ原文のまま返す。
    args / kwargs があるときだけ str.format で埋め込む(原文に波かっこが
    そのまま入っていても、引数が無ければ壊れない)。
    """
    text = msgid
    if _current != "ja":
        text = load_messages(_current).get(msgid, msgid)
    return text.format(*args, **kwargs) if (args or kwargs) else text


def resolve_cli_language(argv: list[str] | None = None) -> str:
    """CLIのメッセージ言語を決める。

    優先順位: 引数の --lang > 環境変数 CHOZU_LANG > OSのロケール。
    OSのロケールが日本語なら ja、それ以外(英語・C・不明)は en。
    AIエージェントやCIは英語の環境で動くことが多いので、日本語と
    分からなければ英語にする。
    """
    argv = list(argv or [])
    for i, a in enumerate(argv):
        code = None
        if a.startswith("--lang="):
            code = a.split("=", 1)[1]
        elif a == "--lang" and i + 1 < len(argv):
            code = argv[i + 1]
        if code and code in available_locales():
            return code
    return _env_language() or detect_language(default="en")


def output_language(explicit: str | None = None) -> str:
    """CSV見出し・プレビューなど、ファイルに残す出力の言語。

    メッセージと違って OS のロケールでは変えない。英語の環境で動かした
    CIやエージェントが、いつのまにか英語の見出しのCSVを作って、後ろの
    処理(列名で読むスクリプトなど)を壊さないようにするため。
    優先順位: 明示の指定 > 環境変数 CHOZU_LANG > ja。
    """
    if explicit and explicit in available_locales():
        return explicit
    return _env_language() or "ja"


def detect_language(default: str = "ja") -> str:
    """OSのロケールから言語を推定する(対応外なら default)。"""
    # Linux / macOS では環境変数が本来の指定。その言語のロケールが入って
    # いない環境(コンテナなど)では getlocale() が "C" を返してしまうので、
    # 先に環境変数を見る。
    for var in ("LC_ALL", "LC_MESSAGES", "LANG"):
        value = _os.environ.get(var)
        if value:
            code = value[:2].lower()
            return code if code in available_languages() else default
    try:
        # Python 3.15 で getdefaultlocale() は削除予定のため getlocale() を
        # 優先し、未設定環境向けに getdefaultlocale() をフォールバックに残す。
        code = (_locale.getlocale()[0] or "")[:2].lower()
        if not code:
            with __import__("warnings").catch_warnings():
                __import__("warnings").simplefilter("ignore",
                                                     DeprecationWarning)
                code = (_locale.getdefaultlocale()[0] or "")[:2].lower()
    except (ValueError, TypeError):
        return default
    return code if code in available_languages() else default


__all__ = [
    "t", "tr", "resolve_cli_language", "output_language",
    "set_language", "get_language", "available_languages",
    "detect_language", "LANGUAGE_NAMES", "language_name", "language_code_of",
]
