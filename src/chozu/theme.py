# -*- coding: utf-8 -*-
"""chozu — 画面とプレビューの色(ここだけで決める)

決まりは2つ:

1. **色だけで区別しない。** 赤と緑、赤と橙は、見分けにくい人がいる。警告には
   文字の印(✕ ! 同)、プレビューの空振りには斜線を付け、色が無くても
   (白黒で印刷しても)分かるようにする。
2. **同じ色は、どの画面でも同じ意味。** 赤=悪い・効いていない、橙=注意、
   青=良い。良いほうを緑にしないのは、赤と見分けにくいため。

文字の色は、白の上でもウィンドウの薄い灰色(#f0f0f0)の上でも
コントラスト比 4.5 以上にする(tests/test_theme.py で確かめている)。
"""

# --- 文字(と、同じ意味の棒) ---
BAD = "#c0392b"         # 悪化・効いていない
WARN = "#a04f00"        # 注意
SAME = "#7a5f33"        # 常に同じ値
GOOD = "#1a66a8"        # 改善・問題なし
NOTE = "#666666"        # 補足

# --- 棒グラフ(文字には使わない) ---
BAR_TYPE = "#34495e"
BAR_TYPE_OPT = "#5d86b0"     # 任意の NG(必須より淡く)
BAR_ITEM = BAD
BAR_SHEET = WARN
BAR_UNUSED = "#7f8c8d"

# --- 囲みの背景 ---
BOX_GOOD = "#e3f0fb"        # この上の文字は GOOD か黒

# --- 表の行の背景 ---
ROW_BAD = "#f8d7da"
ROW_WARN = "#fde9d5"

# --- プレビューのセル ---
CELL_VALUE = "#bfe0fb"      # 拾えた値(水色)
CELL_UNUSED = "#fff3a3"     # 未使用(黄)。見落とされないよう薄くしない
CELL_IGNORED = "#e0e0e0"    # 除外語(灰)


def _hatch(base: str, line: str, gap: int) -> str:
    return (f"repeating-linear-gradient(135deg,{base} 0 {gap}px,"
            f"{line} {gap}px {gap + 2}px)")


CELL_NG2 = _hatch("#f8b4b4", BAD, 5)            # 必須の空振り(赤の斜線)
CELL_NG12 = _hatch("#fbe0e0", "#d98880", 8)     # 任意の空振り(薄く、まばら)
