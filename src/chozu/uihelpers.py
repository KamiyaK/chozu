# -*- coding: utf-8 -*-
"""chozu — GUI の判断ロジック(tkinter に依存しない部分)

画面の部品(ui.py / dashboard.py)から、「どう決めるか」だけを取り出した
純関数の集まり。tkinter を import しないので、画面を起動できない環境でも
テストできる ―― 画面側は、ここで決めた結果を表示するだけにしておく。
"""

from __future__ import annotations

from pathlib import Path
from typing import Callable, Iterable


def job_tag(profile: str, path: "str | Path", taken: Iterable[str],
            *, prefer_plain: bool = False) -> str:
    """ジョブの出力名(タグ)を、他のジョブと重ならないように決める。

    出力ファイルは output_<タグ>.csv なので、タグが同じジョブが2つあると
    後のジョブが前のジョブの結果を上書きする(警告は出ない)。以前は、
    ファイルを1件ずつ追加するとどれもタグが品種名だけになり、これが起きた。

    候補を順に試し、まだ使われていない最初のものを返す:
      1. 品種名だけ(prefer_plain=True のとき。1件だけ追加する場合の従来の名前)
      2. 品種名_ファイル名
      3. 品種名_ファイル名_2, _3, ...(別フォルダの同名ファイルなど)
    Windows のファイル名は大文字小文字を区別しないので、比較もそうする。
    """
    used = {t.casefold() for t in taken}
    stem = Path(path).stem
    candidates = [profile] if prefer_plain else []
    candidates.append(f"{profile}_{stem}")
    for cand in candidates:
        if cand.casefold() not in used:
            return cand
    n = 2
    while f"{profile}_{stem}_{n}".casefold() in used:
        n += 1
    return f"{profile}_{stem}_{n}"


def fit_text(text: str, max_px: int, measure: Callable[[str], int],
             ellipsis: str = "…") -> str:
    """text を、描画幅が max_px に収まる長さへ切り詰める。

    文字数で切ると、全角文字は半角のほぼ2倍の幅があるため、日本語の
    長いラベルが割り当てた幅をはみ出して隣(棒グラフの棒)に重なる。
    実際の描画幅を返す measure(フォントの measure)で測って切る。
    """
    text = str(text)
    if measure(text) <= max_px:
        return text
    lo, hi = 0, len(text)           # 収まる最長の接頭辞を二分探索
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if measure(text[:mid] + ellipsis) <= max_px:
            lo = mid
        else:
            hi = mid - 1
    return text[:lo] + ellipsis


def wheel_steps(delta: int = 0, button: int = 0) -> int:
    """マウスホイールのイベントを、スクロールする行数(下向きが正)にする。

    Windows は delta が ±120 の倍数、macOS は小さな値、X11(Linux)は delta
    ではなくボタン番号 4(上)/5(下)で届く。3通りを1つの数にそろえる。
    """
    if button == 4:
        return -1
    if button == 5:
        return 1
    if not delta:
        return 0
    steps = int(-delta / 120)
    if steps == 0:                  # macOS など、1回の delta が小さい環境
        steps = -1 if delta > 0 else 1
    return steps
