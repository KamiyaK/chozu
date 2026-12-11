# -*- coding: utf-8 -*-
"""chozu.text_normalize — セル値のテキスト正規化戦略

ランドマーク検索の前に、セル値をどう正規化するかを選ぶ。プロファイル
(TOML)ごとに text_normalize キーで指定する(chozu.i18n のUI表示言語とは
独立 ―― UIを英語で使っていても、読む帳票が日本語なら "ja" のままでよい)。

    [SPEC]
    text_normalize = "ja"      # 既定。日本語帳票向け

組み込みの戦略:
    "ja"       NFKC正規化するが、ひらがな/カタカナ/長音符は保護する。
               全角英数「Ａ１」→「A1」、半角カナ「ｶﾅ」→「カナ」。
               日本語帳票の既定。
    "nfkc"     素のNFKC正規化(かな保護なし)。多くの言語で無難。
    "casefold" NFKC + casefold(大小文字を無視)。ラテン文字帳票向け。
    "none"     正規化しない。セル値をそのまま照合する。

独自の戦略を足す場合:
    >>> import chozu
    >>> chozu.text_normalize.register("de", my_german_normalizer)
    その後 TOML で text_normalize = "de" と書けば使われる。
"""

from __future__ import annotations

import re
import unicodedata
from functools import lru_cache
from typing import Callable
from chozu.i18n import tr

#: ひらがな/カタカナ/長音符(NFKC正規化から保護する範囲)
_KANA_RE = re.compile(r"[\u3040-\u309F\u30A0-\u30FF\u30FC]")
_STASH_RE = re.compile(r"\u0000(\d+)\u0000")


def normalize_keep_kana(s: str) -> str:
    """NFKC正規化。ひらがな/カタカナ/長音符は変換せず保護する("ja")。

    半角カナ・全角英数はNFKCの規則どおり正規化される
    (半角ｶﾅ→全角カナ、Ａ１→A1)。ルールの正規表現は、この正規化後の
    文字列に対して評価される。
    """
    kana: list[str] = []

    def _stash(m: re.Match) -> str:
        kana.append(m.group(0))
        return f"\u0000{len(kana) - 1}\u0000"

    tmp = _KANA_RE.sub(_stash, s)
    tmp = unicodedata.normalize("NFKC", tmp)
    return _STASH_RE.sub(lambda m: kana[int(m.group(1))], tmp)


def normalize_nfkc(s: str) -> str:
    """素のNFKC正規化("nfkc")。"""
    return unicodedata.normalize("NFKC", s)


def normalize_casefold(s: str) -> str:
    """NFKC + casefold("casefold")。大小文字を区別しない照合向け。"""
    return unicodedata.normalize("NFKC", s).casefold()


def normalize_none(s: str) -> str:
    """正規化しない("none")。"""
    return s


#: 名前 → 正規化関数
_STRATEGIES: dict[str, Callable[[str], str]] = {
    "ja": normalize_keep_kana,
    "nfkc": normalize_nfkc,
    "casefold": normalize_casefold,
    "none": normalize_none,
}

DEFAULT_STRATEGY = "ja"


def register(name: str, fn: Callable[[str], str]) -> None:
    """独自の正規化戦略を登録する(TOMLの text_normalize から参照可能)。"""
    _STRATEGIES[name] = fn
    get.cache_clear()


def available() -> list[str]:
    return sorted(_STRATEGIES)


@lru_cache(maxsize=None)
def get(name: str) -> Callable[[str], str]:
    """名前から正規化関数を得る。未知の名前は KeyError。

    返される関数は内部でキャッシュされるため、同じ文字列の再正規化は速い。
    """
    if name not in _STRATEGIES:
        raise KeyError(
            tr("未知の正規化戦略 {name!r} (使えるのは: {v})", name=name, v=', '.join(available())))
    fn = _STRATEGIES[name]
    # セル値は同じ文字列が何度も現れるのでキャッシュが効く
    return lru_cache(maxsize=65536)(fn)


__all__ = [
    "normalize_keep_kana", "normalize_nfkc", "normalize_casefold",
    "normalize_none", "register", "available", "get", "DEFAULT_STRATEGY",
]
