# -*- coding: utf-8 -*-
"""chozu — 画面のキー操作(全部の画面で共通)

決まりは1つ: **同じキーは、どの画面でも同じ意味。** その画面に無い操作のキーは
何もしない(別の意味を持たせない)。画面を足すときも、ここにある動作の名前を
選んで bind_keys に渡せば、自然にそろう。

    primary  F5       その画面の主な作業(実行、プレビューで確かめる)
    open     Ctrl+O   ファイルを選ぶ
    stop     Esc      今していることをやめる(実行の中止、画面を閉じる)
    scroll   矢印など  上下に動かす
    help     F1       使えるキーの一覧(どの画面にも自動で付く)

ジョブを消すキーは、わざと用意していない(押し間違えると困るため)。
"""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox
from typing import Callable

from chozu.i18n import t

#: 動作 → (画面に出すキーの名前, tkinter のイベント)。
#: Ctrl+O は、Caps Lock が入っていると大文字の O で届く。
KEYS = {
    "primary": ("F5", ("<F5>",)),
    "open": ("Ctrl+O", ("<Control-o>", "<Control-O>")),
    "stop": ("Esc", ("<Escape>",)),
    "help": ("F1", ("<F1>",)),
}
SCROLL_LABEL = "↑ ↓ / PageUp PageDown / Home End"

#: キー → yview に渡す引数
_SCROLL = {
    "<Up>": ("scroll", -1, "units"), "<Down>": ("scroll", 1, "units"),
    "<Prior>": ("scroll", -1, "pages"), "<Next>": ("scroll", 1, "pages"),
    "<Home>": ("moveto", 0.0), "<End>": ("moveto", 1.0),
}

#: 矢印キーを自分で使う部品。ここに入力位置があるあいだは横取りしない。
_OWN_ARROWS = {"Entry", "TEntry", "TCombobox", "Text", "Treeview", "Listbox",
               "Spinbox", "TSpinbox"}


def with_key(text: str, action: str) -> str:
    """ボタンの文字にキーの名前を添える(「実行 (F5)」)。"""
    return f"{text} ({KEYS[action][0]})"


def bind_keys(window, actions: "dict[str, tuple[Callable, str]]",
              scroll: bool = False) -> None:
    """window にキーを割り当て、F1 の一覧も付ける。

    actions: 動作の名前 → (呼ぶ関数, 一覧に出す説明の i18n キー)
    scroll: 一覧に「上下に動かす」も載せるか(割り当ては bind_scroll)

    関数は呼ぶたびに今の部品を見るもの(lambda: self.btn.invoke() など)を渡す。
    ボタンの invoke なら、押せないときはキーでも何も起きない。
    """
    def show_help() -> None:
        # 説明はその場で引く(途中で言語を切り替えても、今の言語で出る)
        lines = [f"{KEYS[a][0]}  …  {t(desc)}"
                 for a, (_, desc) in actions.items()]
        if scroll:
            lines.append(f"{SCROLL_LABEL}  …  {t('keys.scroll')}")
        lines.append(f"Tab  …  {t('keys.tab')}")
        lines.append(f"{KEYS['help'][0]}  …  {t('keys.help')}")
        messagebox.showinfo(t("keys.title"), "\n".join(lines), parent=window)

    for action, func in [*((a, f) for a, (f, _) in actions.items()),
                         ("help", show_help)]:
        for seq in KEYS[action][1]:
            window.bind(seq, lambda _e, f=func: (f(), "break")[1])


def bind_scroll(window, target: Callable[[], "tk.Misc | None"]) -> None:
    """矢印・PageUp/Down・Home/End で target() の部品を上下に動かす。

    入力欄や表に入力位置があるときは、その部品の動きに任せる。
    """
    def handler(args):
        def run(event):
            cls = event.widget.winfo_class() if hasattr(
                event.widget, "winfo_class") else ""
            if cls in _OWN_ARROWS:
                return None
            view = target()
            if view is None or tuple(view.yview()) == (0.0, 1.0):
                return None             # 全体が見えているときは動かさない
            view.yview(*args)
            return "break"
        return run

    for seq, args in _SCROLL.items():
        window.bind(seq, handler(args))


def make_readable(text: tk.Text) -> None:
    """読むだけの Text を、キーだけで読めるようにする。

    state="disabled" の Text は Tab で止まらず、矢印を押しても見えない
    カーソルが動くだけで画面が動かない。Tab とクリックで選べるようにし、
    矢印などで上下に動かす。文字の選択と Ctrl+C は、もとの動きのまま。
    """
    text.configure(takefocus=1)
    text.bind("<Button-1>", lambda _e: text.focus_set(), add="+")
    for seq, args in _SCROLL.items():
        text.bind(seq, lambda _e, a=args: (text.yview(*a), "break")[1])
