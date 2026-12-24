# -*- coding: utf-8 -*-
"""chozu — 「帳票から設定の下書きを作る」画面(GUI)

コマンドも AI も使えない人が、画面だけで設定づくりを始めるための入口。
中身は `chozu init` と同じ(scaffold.make_draft)で、推定を含む。

作って終わりにしない: 下書きは違うセルを拾っていても値が入っていれば NG に
ならず、「NGシートのみ」のプレビューには出てこない。そこで、下書きを作った
シートのプレビューをこの画面から直接開き、直してはまた確かめられるようにする。
"""

from __future__ import annotations

import queue
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Optional

from chozu import core, keys, scaffold, uihelpers
from chozu import preview as chozu_preview
from chozu.check import check_messages
from chozu.i18n import t

WRAP = 560          # 説明文を折り返す幅(px)


class DraftWindow(tk.Toplevel):
    POLL_MS = 80

    def __init__(self, master, *, on_created: Callable[[Path, str], bool],
                 preview_dir: Callable[[], Path]):
        super().__init__(master)
        self.title(t("draft.title"))
        self.transient(master)
        self._on_created = on_created
        self._preview_dir = preview_dir
        self.excel = tk.StringVar()
        self.sheet = tk.StringVar()
        self.result: Optional[scaffold.DraftResult] = None
        self._source: Optional[str] = None      # 下書きの元にした帳票
        self._q: queue.Queue = queue.Queue()
        self._busy = False
        self._build()
        self._refresh()
        keys.bind_keys(self, {
            "primary": (lambda: self.btn_preview.invoke(), "draft.preview"),
            "open": (lambda: self.btn_pick.invoke(), "draft.select_excel"),
            "stop": (self.destroy, "keys.close"),
        })
        self.focus_set()                # 開いてすぐキーが効くように
        self._after = self.after(self.POLL_MS, self._poll)

    # ---------------------------------------------------------------- 画面
    def _build(self) -> None:
        pad = {"padx": 8, "pady": 4}
        self.columnconfigure(1, weight=1)
        ttk.Label(self, text=t("draft.intro"), wraplength=WRAP,
                  justify="left").grid(row=0, column=0, columnspan=3,
                                       sticky="w", padx=8, pady=(10, 6))
        ttk.Label(self, text=t("draft.excel")).grid(
            row=1, column=0, sticky="e", **pad)
        ttk.Entry(self, textvariable=self.excel, state="readonly",
                  width=56).grid(row=1, column=1, sticky="ew", **pad)
        self.btn_pick = ttk.Button(self, text=t("panel.browse"),
                                   command=self._pick_excel)
        self.btn_pick.grid(row=1, column=2, **pad)

        ttk.Label(self, text=t("draft.sheet")).grid(
            row=2, column=0, sticky="e", **pad)
        self.cmb_sheet = ttk.Combobox(self, textvariable=self.sheet,
                                      state="disabled", width=40)
        self.cmb_sheet.grid(row=2, column=1, sticky="w", **pad)
        self.lbl_sheet = ttk.Label(self, text="", wraplength=WRAP,
                                   justify="left")
        self.lbl_sheet.grid(row=3, column=1, columnspan=2, sticky="w", padx=8)

        self.btn_create = ttk.Button(self, text=t("draft.create"),
                                     command=self._create)
        self.btn_create.grid(row=4, column=1, sticky="w", padx=8, pady=8)
        self.bar = ttk.Progressbar(self, mode="determinate")
        self.bar.grid(row=5, column=0, columnspan=3, sticky="ew", **pad)

        self.lbl_result = ttk.Label(self, text="", wraplength=WRAP,
                                    justify="left")
        self.lbl_result.grid(row=6, column=0, columnspan=3, sticky="w",
                             padx=8, pady=6)
        btns = ttk.Frame(self)
        btns.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(2, 8))
        self.btn_preview = ttk.Button(btns, text=keys.with_key(t("draft.preview"), "primary"),
            command=self._preview)
        self.btn_preview.pack(side="left", **pad)
        editor = ("draft.edit_notepad" if sys.platform.startswith("win")
                  else "draft.edit")
        self.btn_edit = ttk.Button(btns, text=t(editor), command=self._edit)
        self.btn_edit.pack(side="left", **pad)
        ttk.Button(btns, text=keys.with_key(t("draft.close"), "stop"), command=self.destroy).pack(
            side="right", **pad)

    def _refresh(self) -> None:
        """押せるボタンだけを有効にする。"""
        def st(on) -> str:
            return "normal" if on and not self._busy else "disabled"
        self.btn_pick.config(state=st(True))
        self.btn_create.config(state=st(self.sheet.get()))
        many = len(self.cmb_sheet["values"]) > 1
        self.cmb_sheet.config(
            state="readonly" if many and not self._busy else "disabled")
        self.btn_preview.config(state=st(self.result))
        self.btn_edit.config(state=st(self.result))

    # ------------------------------------------------------------ 裏の処理
    def _start(self, work: Callable, done: Callable) -> None:
        """work を別スレッドで動かし、結果を画面側の done に渡す。"""
        self._busy = True
        self.bar.config(mode="indeterminate")
        self.bar.start(12)
        self._refresh()

        def run() -> None:
            try:
                self._q.put((done, work(), None))
            except Exception as e:              # 画面側で伝える
                self._q.put((done, None, e))

        threading.Thread(target=run, daemon=True).start()

    def _poll(self) -> None:
        try:
            while True:
                done, value, error = self._q.get_nowait()
                self._busy = False
                self.bar.stop()
                # 止めただけでは途中の印が残り、まだ動いているように見える
                self.bar.config(mode="determinate", value=0)
                if error is not None:
                    messagebox.showerror(t("dialog.error"), str(error),
                                         parent=self)
                else:
                    done(value)
                self._refresh()
        except queue.Empty:
            pass
        self._after = self.after(self.POLL_MS, self._poll)

    def destroy(self) -> None:
        # 閉じたあとに _poll が動いて、消えた部品に触らないようにする
        if self._after is not None:
            self.after_cancel(self._after)
            self._after = None
        super().destroy()

    # ---------------------------------------------------------------- 操作
    def _pick_excel(self) -> None:
        p = filedialog.askopenfilename(
            parent=self, title=t("draft.select_excel"),
            filetypes=[(t("dialog.filter_excel"), uihelpers.WORKBOOK_PATTERNS),
                       (t("dialog.filter_all"), "*.*")])
        if p:
            self.load_excel(p)

    def load_excel(self, path: str) -> None:
        def work():
            return core.WorkbookReader(path, need_formats=False).sheet_names

        def done(names):
            self.excel.set(path)
            self.cmb_sheet["values"] = names
            self.sheet.set(names[0] if names else "")
            self.lbl_sheet.config(
                text=t("draft.sheet_hint", n=len(names))
                if len(names) > 1 else "")

        self._start(work, done)

    def _create(self) -> None:
        cand = uihelpers.draft_path(self.excel.get(), t("draft.file_suffix"))
        p = filedialog.asksaveasfilename(
            parent=self, title=t("draft.save_title"),
            initialdir=str(cand.parent), initialfile=cand.name,
            defaultextension=".toml",
            filetypes=[(t("dialog.filter_toml"), "*.toml")])
        if p:
            self.create_draft(p)

    def create_draft(self, out: str) -> None:
        excel, sheet = self.excel.get(), self.sheet.get()

        def done(res: scaffold.DraftResult):
            if not res.rules:
                self.lbl_result.config(
                    text=t("draft.no_rules", sheet=res.sheet))
                return
            self.result, self._source = res, excel
            loaded = self._on_created(res.out, res.profile_name)
            self.lbl_result.config(text="\n".join([
                t("draft.created", sheet=res.sheet, name=res.out.name),
                t("draft.next"),
                t("draft.loaded" if loaded else "draft.not_loaded")]))

        self._start(lambda: scaffold.make_draft(excel, out, sheet=sheet), done)

    def _preview(self) -> None:
        res, excel = self.result, self._source
        out_dir = self._preview_dir()

        def work():
            # 手で直したあとにも押されるので、先に検証する
            errors = [f"{where}: {text}"
                      for level, where, text in check_messages(res.out)
                      if level == "ERROR"]
            if errors:
                raise core.ProfileError(
                    t("draft.has_errors") + "\n\n" + "\n".join(errors[:5]))
            return chozu_preview.build_previews(
                excel, res.profile_name, res.out, sheets=[res.sheet],
                out_dir=out_dir, tag=res.out.stem)

        def done(paths):
            for p in paths:
                webbrowser.open(Path(p).resolve().as_uri())

        self._start(work, done)

    def _edit(self) -> None:
        path = self.result.out
        try:
            subprocess.Popen(uihelpers.text_editor_command(path, sys.platform))
        except OSError:
            messagebox.showinfo(t("draft.title"),
                                t("draft.edit_failed", path=path), parent=self)
