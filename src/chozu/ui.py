# -*- coding: utf-8 -*-
"""chozu — 帳票型Excel抽出ツール(GUI)

chozu_core.py を呼び出す Tkinter フロントエンド。
UI自体は標準ライブラリのみで動作(コア側で python-calamine が必要)。

使い方:
    python chozu_ui.py

1. 設定TOMLを選択(品種リストが自動で読み込まれる)
2. 品種を選び「ファイル追加」で入力Excelをジョブ一覧に登録
3. 出力先を選び「実行」
"""

from __future__ import annotations

import logging
import os
import queue
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from chozu import core, i18n, uihelpers
from chozu import dashboard as chozu_dashboard
from chozu import draftwindow, keys, settings, theme
from chozu import preview as chozu_preview
from chozu.check import check_messages, split_by_profile
from chozu.i18n import t
from chozu.i18n import tr

logger = logging.getLogger("chozu")


class QueueLogHandler(logging.Handler):
    """ワーカースレッドのログをキュー経由でUIへ渡す。"""

    def __init__(self, q: queue.Queue):
        super().__init__()
        self.q = q
        self.setFormatter(logging.Formatter("%(asctime)s %(message)s", "%H:%M:%S"))

    def emit(self, record: logging.LogRecord) -> None:
        self.q.put(("log", self.format(record)))


#: プレビューHTMLの出力対象(選択欄の並び順)
_PREVIEW_KEYS = ("none", "ng", "unused", "ng_unused", "notices", "all")


class App(tk.Tk):
    POLL_MS = 100

    def __init__(self):
        super().__init__()
        # 言語はウィジェット生成より先に確定させる(文言は生成時に埋まるため)
        saved = settings.load()
        i18n.set_language(
            saved["language"]
            if saved["language"] in i18n.available_languages()
            else i18n.detect_language())
        self.title(t("app.title"))
        self.geometry("820x620")
        self.minsize(700, 500)

        self.toml_path = tk.StringVar(value=core.DEFAULT_TOML)
        self.out_dir = tk.StringVar(value=str(Path("./out").resolve()))
        self.profile = tk.StringVar()
        self.debug_mode = tk.BooleanVar(value=False)
        self.ng_in_csv = tk.BooleanVar(value=True)      # NG1/NG2を本体CSVへ
        self.clean_values = tk.BooleanVar(value=True)   # 図番表記クリーンアップ
        self.timestamp = tk.BooleanVar(value=False)     # 出力名に日時を付ける
        self.collect_stats = tk.BooleanVar(value=True)  # 分析用の集計を取る
        self.preview_mode = tk.StringVar(value=t(
            f"options.preview_{saved['preview']}"
            if saved["preview"] in _PREVIEW_KEYS else "options.preview_none"))
        self.preview_suggest = tk.BooleanVar(value=False)  # ニアミス提案
        # 「詳細設定」にたたむ項目と、その初期値。閉じていても、初期値から
        # 変えた件数をボタンに出す(隠れた設定が気づかれずに効くのを防ぐ)。
        self.detail_options = [
            ("options.ng_in_csv", self.ng_in_csv),
            ("options.clean_values", self.clean_values),
            ("options.timestamp", self.timestamp),
            ("options.collect_stats", self.collect_stats),
            ("options.debug_log", self.debug_mode),
            ("options.suggest", self.preview_suggest),
        ]
        self.detail_defaults = [v.get() for _, v in self.detail_options]
        # 前に実行したときの状態に戻す。件数は「前回」ではなく初期値と比べる
        # ので、引き継いだ設定があることに起動直後から気づける。
        for key, var in self.detail_options:
            if var is not self.debug_mode and key in saved["options"]:
                var.set(saved["options"][key])
        self.details_open = False
        for _, var in self.detail_options:
            var.trace_add("write", lambda *_: self._refresh_details())
        self.language = tk.StringVar(
            value=i18n.language_name(i18n.get_language()))

        self.jobs: list[dict] = []       # {path, variety, tag, iid}
        self.q: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.cancel_event = threading.Event()   # 実行中の中止要求
        # この画面で書き出したファイル → (元の帳票, プロファイル, 更新時刻)。
        # 同じ帳票の出し直しでは、上書きの確認を出さない。
        self._written: dict = {}
        # 直近実行の集計(ダッシュボード/差分用)。全ジョブ分を束ねる。
        self.last_ngs: list = []
        self.last_coverage = None
        self.last_stats = None          # RunStats(分析タブの元データ)

        self._build_widgets()
        # メイン画面の Esc は、実行中の中止だけ。画面は閉じない(並べたジョブや
        # 結果を、押し間違いで失わないように)。
        keys.bind_keys(self, {
            "primary": (self._run, "keys.main_run"),
            "stop": (self._cancel, "keys.main_stop"),
            "open": (self._add_files, "keys.main_open"),
        }, scroll=True)
        self._reload_varieties(silent=True)
        self.after(self.POLL_MS, self._poll_queue)

    # ------------------------------------------------------------------ UI
    def _build_widgets(self) -> None:
        pad = {"padx": 6, "pady": 3}

        # --- 設定 ---
        frm_cfg = ttk.LabelFrame(self, text=t("panel.settings"))
        frm_cfg.pack(fill="x", **pad)
        frm_cfg.columnconfigure(1, weight=1)

        ttk.Label(frm_cfg, text=t("panel.config_toml")).grid(row=0, column=0, sticky="e", **pad)
        ttk.Entry(frm_cfg, textvariable=self.toml_path).grid(
            row=0, column=1, sticky="ew", **pad)
        ttk.Button(frm_cfg, text=t("panel.browse"), command=self._pick_toml).grid(
            row=0, column=2, **pad)

        ttk.Label(frm_cfg, text=t("panel.output_dir")).grid(row=2, column=0, sticky="e", **pad)
        ttk.Entry(frm_cfg, textvariable=self.out_dir).grid(
            row=2, column=1, sticky="ew", **pad)
        ttk.Button(frm_cfg, text=t("panel.browse"), command=self._pick_out_dir).grid(
            row=2, column=2, **pad)

        # 実行のたびに変えうるものだけを表に出す。1行に全部並べると、
        # 最初の大きさの画面では右側が切れて見えない。
        row = ttk.Frame(frm_cfg)
        row.grid(row=3, column=0, columnspan=3, sticky="w")
        ttk.Label(row, text=t("panel.profile")).pack(side="left", **pad)
        self.cmb_profile = ttk.Combobox(
            row, textvariable=self.profile, state="readonly", width=12)
        self.cmb_profile.pack(side="left", **pad)
        ttk.Label(row, text=t("panel.preview_html")).pack(side="left", **pad)
        self.cmb_preview = ttk.Combobox(
            row, textvariable=self.preview_mode, state="readonly", width=16,
            values=[t(f"options.preview_{k}") for k in _PREVIEW_KEYS])
        self.cmb_preview.pack(side="left", **pad)
        self.btn_recent = ttk.Menubutton(row, text=t("recent.button"))
        self.btn_recent.pack(side="left", **pad)
        # 開くたびに読み直す(もう1つの画面で使ったものも出るように)
        self.menu_recent = tk.Menu(self.btn_recent, tearoff=False,
                                   postcommand=self._fill_recent)
        self.btn_recent["menu"] = self.menu_recent
        self._fill_recent()
        self.btn_details = ttk.Button(row, command=self._toggle_details)
        self.btn_details.pack(side="left", **pad)

        self.frm_details = ttk.Frame(frm_cfg)
        self.frm_details.grid(row=4, column=0, columnspan=3, sticky="w")
        for n, (key, var) in enumerate(self.detail_options):
            ttk.Checkbutton(self.frm_details, text=t(key), variable=var).grid(
                row=n // 3, column=n % 3, sticky="w", **pad)
        last = ttk.Frame(self.frm_details)
        last.grid(row=2, column=0, columnspan=3, sticky="w")
        # 言語の右に置くと、言語まで戻すように見えるので左に置く
        self.btn_reset = ttk.Button(last, text=t("panel.details_reset"),
                                    command=self._reset_details)
        self.btn_reset.pack(side="left", **pad)
        ttk.Label(last, text=t("panel.language")).pack(side="left", **pad)
        cmb_lang = self.cmb_lang = ttk.Combobox(
            last, textvariable=self.language, state="readonly", width=8,
            values=[i18n.language_name(c) for c in i18n.available_languages()])
        cmb_lang.pack(side="left", **pad)
        cmb_lang.bind("<<ComboboxSelected>>", self._on_language_change)
        # 設定を作るときだけ使うので、毎回見える所には置かない
        self.btn_draft = ttk.Button(
            self.frm_details, text=t("draft.open_button"),
            command=self._open_draft)
        self.btn_draft.grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        self.lbl_changed = ttk.Label(frm_cfg, foreground=theme.WARN)
        self.lbl_changed.grid(row=5, column=0, columnspan=3, sticky="w", **pad)
        self._refresh_details()

        # --- ジョブ一覧 ---
        frm_jobs = ttk.LabelFrame(self, text=t("jobs.title"))
        frm_jobs.pack(fill="both", expand=True, **pad)

        btns = ttk.Frame(frm_jobs)
        btns.pack(fill="x")
        ttk.Button(btns, text=t("jobs.add_files"), command=self._add_files).pack(
            side="left", **pad)
        ttk.Button(btns, text=t("jobs.add_folder"), command=self._add_folder).pack(
            side="left", **pad)
        ttk.Button(btns, text=t("jobs.remove_selected"), command=self._remove_selected).pack(
            side="left", **pad)
        ttk.Button(btns, text=t("jobs.clear_all"), command=self._clear_jobs).pack(
            side="left", **pad)

        cols = ("file", "profile", "tag", "status")
        self.tree = ttk.Treeview(frm_jobs, columns=cols, show="headings", height=6)
        for c, (title, w) in zip(cols, [(t("jobs.col_file"), 380), (t("jobs.col_profile"), 90),
                                        (t("jobs.col_tag"), 110),
                                        (t("jobs.col_status"), 130)]):
            self.tree.heading(c, text=title)
            self.tree.column(c, width=w, anchor="w")
        self.tree.pack(fill="both", expand=True, padx=6, pady=3)

        # --- 実行 ---
        frm_run = ttk.Frame(self)
        frm_run.pack(fill="x", **pad)
        # 実行/中止は同じ位置を共有し、実行中だけ入れ替える。ボタンが増えず
        # 「今押せるのはどちらか」が一目で分かる。
        # 専用の入れ物に入れておくのが要点 ―― 直接 frm_run へ pack し直すと
        # 再表示のたびに左詰めの「末尾」へ回り、他のボタンより右へ移動して
        # しまう。入れ物の位置は動かないので、常に左端に留まる。
        self._run_slot = ttk.Frame(frm_run)
        self._run_slot.pack(side="left")
        self.btn_run = ttk.Button(self._run_slot, text=keys.with_key(t("run.run"), "primary"),
                                  command=self._run)
        self.btn_run.pack(**pad)
        self.btn_cancel = ttk.Button(
            self._run_slot, text=keys.with_key(t("run.cancel"), "stop"),
            command=self._cancel)
        self._run_btn_pack = dict(pad)
        # 実行中に btn_run と入れ替えて表示する(初期状態では出さない)
        ttk.Button(frm_run, text=t("run.validate"),
                   command=self._validate).pack(side="left", **pad)
        ttk.Button(frm_run, text=t("run.dashboard"),
                   command=self._open_dashboard).pack(side="left", **pad)
        ttk.Button(frm_run, text=t("run.diff"),
                   command=self._open_diff).pack(side="left", **pad)
        self.progress = ttk.Progressbar(frm_run, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True, **pad)
        self.lbl_progress = ttk.Label(frm_run, text=t("run.idle"))
        self.lbl_progress.pack(side="left", **pad)

        # --- ログ ---
        frm_log = ttk.LabelFrame(self, text=t("run.log"))
        frm_log.pack(fill="both", expand=True, **pad)
        self.txt_log = tk.Text(frm_log, height=10, state="disabled",
                               font=("Consolas", 9))
        sb = ttk.Scrollbar(frm_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt_log.pack(fill="both", expand=True)
        keys.make_readable(self.txt_log)

    # ----------------------------------------------------------- callbacks
    def _preview_key(self) -> str:
        """プレビュー選択の表示ラベルを内部キー(none/ng/all)へ変換する。"""
        label = self.preview_mode.get()
        for key in _PREVIEW_KEYS:
            if label == t(f"options.preview_{key}"):
                return key
        return "none"

    def _on_language_change(self, *_a) -> None:
        """言語を切り替える。ウィジェットを作り直して文言を反映する。"""
        name = self.language.get()
        code = i18n.language_code_of(name) or i18n.get_language()
        if code == i18n.get_language():
            return
        if self.worker is not None and self.worker.is_alive():
            # 言語の切り替えは画面を作り直す。実行中に行うと中止ボタンが
            # 消え、ジョブの状態表示も「待機」に戻ってしまうので受け付けない
            # (実行中は選択欄自体も無効にしてある。これは念のための二重の守り)。
            self.language.set(i18n.language_name(i18n.get_language()))
            return
        prev_key = self._preview_key()
        i18n.set_language(code)
        # 文言はウィジェット生成時に確定するため、作り直す
        for w in self.winfo_children():
            w.destroy()
        self._build_widgets()
        self.title(t("app.title"))
        self.preview_mode.set(t(f"options.preview_{prev_key}"))
        self._reload_varieties(silent=True)
        # ジョブ一覧を復元
        for job in self.jobs:
            job["iid"] = self.tree.insert(
                "", "end", values=(job["path"], job["profile"],
                                   job["tag"], t("status.waiting")))

    def _pick_toml(self) -> None:
        p = filedialog.askopenfilename(
            title=t("dialog.select_toml"),
            filetypes=[(t("dialog.filter_toml"), "*.toml"),
                       (t("dialog.filter_all"), "*.*")])
        if p:
            self.toml_path.set(p)
            self._reload_varieties()

    def _fill_recent(self) -> None:
        """「最近使った設定」の中身を作る。"""
        menu = self.menu_recent
        menu.delete(0, "end")
        paths = settings.load()["recent"]
        for p in paths:
            # ファイル名だけでは同じ名前のものを区別できないので、場所も出す
            menu.add_command(
                label=t("recent.item", name=Path(p).name, dir=Path(p).parent),
                command=lambda p=p: self._use_recent(p))
        if not paths:
            menu.add_command(label=t("recent.empty"), state="disabled")
            return
        menu.add_separator()
        menu.add_command(label=t("recent.clear"),
                         command=settings.clear_recent)

    def _use_recent(self, path: str) -> None:
        if not Path(path).is_file():
            # 共有フォルダにつながっていないだけのこともあるので、勝手に消さない
            if messagebox.askyesno(t("recent.missing_title"),
                                   t("recent.missing", path=path),
                                   default="no"):
                settings.remove_recent(path)
            return
        self.toml_path.set(path)
        self._reload_varieties()

    def _remember(self) -> None:
        """今の設定を覚える(実行を始めるときに呼ぶ)。"""
        settings.update(
            options={key: var.get() for key, var in self.detail_options
                     if var is not self.debug_mode},
            language=i18n.get_language(), preview=self._preview_key())
        settings.add_recent(self.toml_path.get())

    def _confirm_overwrite(self) -> bool:
        """前の結果を上書きするなら確認する。続けてよければ True。

        この画面で同じ帳票・同じプロファイルから書き出し、その後だれも
        触っていないファイルは聞かない。設定を直しては出し直す作業のたびに
        聞くと、読まずに「はい」を押すようになり、確認の意味が無くなる。
        """
        if self.timestamp.get():
            return True                 # 毎回ちがう名前になる
        out_dir = Path(self.out_dir.get())
        found = []
        for job in self.jobs:
            for name in core.output_names(job["tag"]):
                path = out_dir / name
                try:
                    now = path.stat().st_mtime_ns
                except OSError:
                    continue            # まだ無い
                if self._written.get(os.path.abspath(path)) != (
                        job["path"], job["profile"], now):
                    found.append(name)
        if not found:
            return True
        names = "\n".join(f"  {n}" for n in found[:5])
        if len(found) > 5:
            names += "\n" + t("overwrite.more", n=len(found) - 5)
        return messagebox.askyesno(
            t("overwrite.title"),
            t("overwrite.msg", dir=out_dir.resolve(), names=names),
            icon="warning", default="no")

    def _note_written(self, job: dict, paths) -> None:
        for path in paths:
            try:
                self._written[os.path.abspath(path)] = (
                    job["path"], job["profile"], Path(path).stat().st_mtime_ns)
            except OSError:
                pass

    def _toggle_details(self) -> None:
        self.details_open = not self.details_open
        self._refresh_details()

    def _reset_details(self) -> None:
        """詳細設定のチェックだけを初期値に戻す(言語とプレビューは変えない)。"""
        for (_, var), default in zip(self.detail_options, self.detail_defaults):
            var.set(default)

    def _refresh_details(self) -> None:
        """詳細設定の開閉と、初期値から変えた件数の表示を合わせる。"""
        n = sum(var.get() != default for (_, var), default
                in zip(self.detail_options, self.detail_defaults))
        self.btn_details.config(
            text=f"{t('panel.details')} {'▾' if self.details_open else '▸'}")
        # 件数をボタンに入れると、最初の大きさの画面で右端が切れる。
        # チェック欄より下に出すので、押している最中に欄が動くこともない
        self.lbl_changed.config(text=t("panel.details_changed", n=n))
        if n:
            self.lbl_changed.grid()
        else:
            self.lbl_changed.grid_remove()
        self.btn_reset.config(state="normal" if n else "disabled")
        if self.details_open:
            self.frm_details.grid()
        else:
            self.frm_details.grid_remove()

    def _open_draft(self) -> None:
        """「帳票から設定の下書きを作る」画面を開く(開いていれば前に出す)。"""
        win = getattr(self, "draft_window", None)
        if win is not None and win.winfo_exists():
            win.lift()
            win.focus_set()
            return
        self.draft_window = draftwindow.DraftWindow(
            self, on_created=self._use_draft,
            preview_dir=lambda: Path(self.out_dir.get()) / "preview")

    def _use_draft(self, path: Path, profile: str) -> bool:
        """作った下書きを設定欄に読み込む。読み込んだら True。

        ジョブが残っているときは切り替えない。ジョブは前の設定の
        プロファイル名を持っているので、設定だけ替えると実行できなくなる。
        """
        if self.jobs or (self.worker is not None and self.worker.is_alive()):
            return False
        self.toml_path.set(str(path))
        self._reload_varieties()
        self.profile.set(profile)
        return True

    def _reload_varieties(self, silent: bool = False) -> None:
        """TOMLから品種キー一覧をコンボボックスへ読み込む。"""
        path = Path(self.toml_path.get())
        if not path.is_file():
            if not silent:
                messagebox.showerror(t("dialog.error"), t("dialog.toml_not_found", path=path))
            return
        try:
            # core.read_toml: メモ帳が付けるBOMを外し、UTF-8 以外で保存された
            # 設定には保存し直し方を伝える(抽出・check と同じ読み方)。
            params = core.read_toml(path)
        except core.ProfileError as e:
            messagebox.showerror(t("dialog.toml_syntax_error"),
                                 t("dialog.toml_parse_failed",
                                   name=path.name, e=e))
            return
        if core.read_schema_version(params) is None:
            messagebox.showwarning(
                t("dialog.schema_missing"),
                t("dialog.schema_missing_msg", name=path.name,
                  ver=core.SUPPORTED_SCHEMA))
        keys = [k for k in params if k not in core.RESERVED_TABLES]
        self.cmb_profile["values"] = keys
        if keys and self.profile.get() not in keys:
            self.profile.set(keys[0])
        self._log(t("log.profiles_loaded", names=", ".join(keys)))

    def _pick_out_dir(self) -> None:
        p = filedialog.askdirectory(title=t("dialog.select_out_dir"))
        if p:
            self.out_dir.set(p)

    def _add_files(self) -> None:
        if not self.profile.get():
            messagebox.showwarning(t("dialog.no_profile"), t("dialog.no_profile_msg"))
            return
        paths = filedialog.askopenfilenames(
            title=t("dialog.select_excel"),
            filetypes=[(t("dialog.filter_excel"), uihelpers.WORKBOOK_PATTERNS),
                       (t("dialog.filter_all"), "*.*")])
        for p in paths:
            profile = self.profile.get()
            # 出力名は他のジョブと重ならないように決める(重なると後のジョブが
            # 前のジョブの output_<タグ>.csv を上書きする)。1件だけ追加する
            # ときは従来どおり品種名だけ ―― ただし既に使われていなければ。
            tag = uihelpers.job_tag(profile, p, self._taken_tags(),
                                    prefer_plain=len(paths) == 1)
            iid = self.tree.insert("", "end",
                                   values=(p, profile, tag, t("status.waiting")))
            self.jobs.append({"path": p, "profile": profile,
                              "tag": tag, "iid": iid})

    def _add_folder(self) -> None:
        """フォルダ内の全Excelをジョブ登録(~$ロックファイルは除外)。"""
        if not self.profile.get():
            messagebox.showwarning(t("dialog.no_profile"), t("dialog.no_profile_msg"))
            return
        folder = filedialog.askdirectory(title=t("dialog.select_folder"))
        if not folder:
            return
        paths = uihelpers.workbooks_in(folder)
        if not paths:
            messagebox.showinfo(t("dialog.no_excel"), t("dialog.no_excel_msg"))
            return
        profile = self.profile.get()
        for p in paths:
            tag = uihelpers.job_tag(profile, p, self._taken_tags())
            iid = self.tree.insert("", "end",
                                   values=(str(p), profile, tag, t("status.waiting")))
            self.jobs.append({"path": str(p), "profile": profile,
                              "tag": tag, "iid": iid})
        self._log(t("log.folder_added", n=len(paths)))

    def _taken_tags(self) -> list[str]:
        """登録済みジョブの出力名(新しいジョブの名前が重ならないように使う)。"""
        return [j["tag"] for j in self.jobs]

    def _remove_selected(self) -> None:
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.jobs = [j for j in self.jobs if j["iid"] != iid]

    def _clear_jobs(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.jobs.clear()

    # ------------------------------------------------------- validate / view
    def _validate(self, silent: bool = False, profiles=None) -> int:
        """設定TOMLを静的検証し、結果をログに出す。戻り値はエラー件数。

        silent=True のときはダイアログを出さない(実行前チェック用)。
        profiles を渡すと(実行前チェック)、その品種に関わるエラーだけを
        数える。今回使わない品種のエラーは警告としてログに出すだけにし、
        関係のない品種の誤りで実行を止めない。検証ボタン(profiles=None)は
        従来どおり全品種を対象にする。
        """
        toml_path = Path(self.toml_path.get())
        try:
            msgs = check_messages(toml_path)
        except Exception as e:                       # 想定外もUIを止めない
            self._log(t("validate.line", level="ERROR", where="(check)",
                        text=str(e)))
            if not silent:
                messagebox.showerror(t("validate.title"), str(e))
            return 1
        others: list = []
        if profiles is not None:
            msgs, others = split_by_profile(msgs, profiles)
        skipped = sum(1 for lv, _, _ in others if lv == "ERROR")
        if skipped:
            # 止めはしないが、見落とされないよう先頭にまとめて出す
            self._log(t("validate.other_profiles", n=skipped))
        for lv, where, text in others:
            self._log(t("validate.line",
                        level="WARN" if lv == "ERROR" else lv,
                        where=where, text=text))
        errors = sum(1 for lv, _, _ in msgs if lv == "ERROR")
        warns = len(msgs) - errors + len(others)
        for lv, where, text in msgs:
            self._log(t("validate.line", level=lv, where=where, text=text))
        summary = t("validate.summary", e=errors, w=warns)
        self._log(f"--- {toml_path.name}: {summary} ---")
        if not silent:
            if not msgs:
                messagebox.showinfo(t("validate.title"), t("validate.ok"))
            elif errors:
                messagebox.showerror(t("validate.title"), summary)
            else:
                messagebox.showwarning(t("validate.title"), summary)
        return errors

    def _show_cancel(self, running: bool) -> None:
        """実行中は「中止」、それ以外は「実行」を同じ位置に表示する。"""
        if running:
            self.btn_run.pack_forget()
            self.btn_cancel.config(state="normal")
            self.btn_cancel.pack(**self._run_btn_pack)
        else:
            self.btn_cancel.pack_forget()
            self.btn_run.pack(**self._run_btn_pack)
            self.btn_run.config(state="normal")
        # 実行中は言語を切り替えられないようにする(_on_language_change 参照)
        self.cmb_lang.config(state="disabled" if running else "readonly")

    def _cancel(self) -> None:
        """実行の中止を要求する。

        処理中のシートは走り切ってから止まる(中途半端な出力を作らないため)。
        押した直後にボタンを無効化して二度押しを防ぎ、待たされていることが
        分かるようラベルを切り替える。
        """
        if (self.worker is None or not self.worker.is_alive()
                or self.cancel_event.is_set()):
            return
        self.cancel_event.set()
        self.btn_cancel.config(state="disabled")   # 二度押し防止
        self.lbl_progress.config(text=t("run.cancelling"))

    def _open_dashboard(self) -> None:
        """NG/UNUSEDダッシュボードを開く。実行前でも空で開ける
        (別のNG.csvを開く導線があるため)。"""
        chozu_dashboard.open_dashboard(
            self, self.last_ngs, self.last_coverage, stats=self.last_stats)

    def _open_diff(self) -> None:
        """過去のNG.csvを選び、直近実行の結果と差分比較する。"""
        if not self.last_ngs and self.last_coverage is None:
            messagebox.showinfo(t("diff.need_run_title"), t("diff.need_run"))
            return
        p = filedialog.askopenfilename(
            title=t("diff.pick_title"),
            filetypes=[("CSV", "*.csv"), (t("dialog.filter_all"), "*.*")])
        if not p:
            return
        try:
            chozu_dashboard.open_diff(self, self.last_ngs, p)
        except Exception as e:
            messagebox.showerror(t("dialog.error"), str(e))

    # ----------------------------------------------------------------- run
    def _run(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        if not self.jobs:
            messagebox.showwarning(t("dialog.no_jobs"), t("dialog.no_jobs_msg"))
            return

        # 実行前の自動検証。設定にエラーがあれば全件実行を止める(無駄防止)。
        if not any(isinstance(h, QueueLogHandler) for h in logger.handlers):
            logger.addHandler(QueueLogHandler(self.q))
        if self._validate(silent=True,
                          profiles={j["profile"] for j in self.jobs}) > 0:
            messagebox.showerror(t("validate.blocked_title"),
                                 t("validate.blocked"))
            return

        if not self._confirm_overwrite():
            return
        self._remember()

        # 直近実行の集計をリセット(このRunの結果で置き換える)
        self.last_ngs = []
        self.last_coverage = None
        self.last_stats = None

        self.cancel_event.clear()
        self._show_cancel(True)
        logger.setLevel(logging.DEBUG if self.debug_mode.get() else logging.INFO)
        if not any(isinstance(h, QueueLogHandler) for h in logger.handlers):
            logger.addHandler(QueueLogHandler(self.q))

        jobs = list(self.jobs)
        toml_path = self.toml_path.get()
        out_dir = self.out_dir.get()
        debug = self.debug_mode.get()
        ng_placeholders = self.ng_in_csv.get()
        clean_values = self.clean_values.get()
        timestamp = self.timestamp.get()
        collect_stats = self.collect_stats.get()
        # 表示ラベルを内部キーへ。言語を切り替えても判定が壊れないようにする。
        preview_mode = self._preview_key()
        preview_suggest = self.preview_suggest.get()

        def work() -> None:
            # 完了通知("done")は finally で必ず送る。これがないと、想定外の
            # 例外でワーカーが停止したとき UI が "done" を待ち続け、実行ボタン
            # が無効・ステータスが「処理中」のまま固着する。
            #
            # 重要: ここでは例外を握りつぶさない。finally は通知を保証するだけで、
            # 例外自体はそのまま伝播させる(except で拾ってログして黙らせると、
            # KeyboardInterrupt/SystemExit まで飲み込んでしまい、プログラムの
            # 停止やデバッグを妨げる)。個々のジョブの失敗は下の
            # except Exception でジョブ単位に処理し、処理を継続する。それでも
            # すり抜ける致命的な例外(BaseException 系や想定外のバグ)は、
            # finally で "done" を送った直後にそのまま上へ伝播し、スレッドの
            # 既定ハンドラがトレースバックを出す。
            try:
                agg_ngs: list = []
                cov_parts: list = []
                agg_stats = None
                for job in jobs:
                    self.q.put(("status", job["iid"], t("status.running")))
                    extracted = False       # CSV を書き終えたか
                    try:
                        res = core.run_extraction(
                            job["path"], job["profile"], toml_path,
                            out_dir=out_dir, out_tag=job["tag"], debug=debug,
                            ng_placeholders=ng_placeholders,
                            clean_values=clean_values,
                            timestamp=timestamp,
                            collect_stats=collect_stats,
                            should_cancel=self.cancel_event.is_set,
                            progress=lambda i, n, name: self.q.put(
                                ("progress", i, n, name)),
                        )
                        extracted = True
                        self._note_written(job, (res.csv_path, res.ng_path))
                        agg_ngs.extend(res.ngs)
                        if res.coverage is not None:
                            cov_parts.append((job["profile"], res.coverage))
                        if res.stats is not None:
                            res.stats.group = job["profile"]
                            if agg_stats is None:
                                agg_stats = res.stats
                            else:
                                agg_stats.merge(res.stats)
                        if preview_mode != "none":
                            preview_dir = Path(out_dir) / "preview"
                            t_prev = time.perf_counter()
                            # 抽出と同じプログレスバーをプレビュー生成でも動かす。
                            # 完了通知("done")までバーが埋まったままにならない。
                            prev_progress = lambda i, n, name: self.q.put(
                                ("progress", i, n,
                                 t("run.preview_progress", name=name)))
                            if preview_mode == "all":
                                written = chozu_preview.build_previews(
                                    job["path"], job["profile"], toml_path,
                                    which="all", out_dir=preview_dir,
                                    should_cancel=self.cancel_event.is_set,
                                    tag=job["tag"], suggest=preview_suggest,
                                    progress=prev_progress,
                                    # 抽出のログで知らせてある
                                    warn_outside=False)
                            else:
                                # 対象シートは抽出結果から割り出す。全シートを
                                # 再走査せずに済む(大幅高速化)。
                                #   ng        … 必須NG(NG1/NG2)のシート
                                #   unused    … 未使用セルのあるシート
                                #   ng_unused … その和集合
                                #   notices   … 値の申告のあるシート
                                unused_sheets = {
                                    n.sheet for n in res.ngs
                                    if n.ng_type == "UNUSED"}
                                if preview_mode == "unused":
                                    wanted = unused_sheets
                                elif preview_mode == "ng_unused":
                                    wanted = set(res.ng_sheets) | unused_sheets
                                elif preview_mode == "notices":
                                    wanted = set(res.notice_sheets)
                                else:
                                    wanted = set(res.ng_sheets)
                                # 出力順はブック内のシート順で決定論的に保つ
                                seen = list(dict.fromkeys(
                                    list(res.ng_sheets)
                                    + [n.sheet for n in res.ngs]
                                    + list(res.notice_sheets)))
                                targets = [s for s in seen if s in wanted]
                                written = chozu_preview.build_previews(
                                    job["path"], job["profile"], toml_path,
                                    sheets=targets, out_dir=preview_dir,
                                    should_cancel=self.cancel_event.is_set,
                                    tag=job["tag"], suggest=preview_suggest,
                                    progress=prev_progress,
                                    # 抽出のログで知らせてある
                                    warn_outside=False)
                            logger.info(t("log.preview_done",
                                          name=Path(job["path"]).name,
                                          n=len(written),
                                          sec=time.perf_counter() - t_prev,
                                          dir=preview_dir))
                        self.q.put(("status", job["iid"],
                                    t("status.done", n=res.ng_count)))
                    except core.Cancelled as e:
                        # 中止は失敗ではない。残りのジョブも実行しない。
                        self.q.put(("status", job["iid"],
                                    t("status.cancelled")))
                        logger.info("%s", e)
                        if extracted:
                            # プレビューの途中で止めた。CSV はもうできている
                            logger.info(t("log.cancelled_after_csv"))
                        break
                    except Exception as e:  # ジョブ単位で継続
                        logger.exception(tr("ジョブ失敗: {0}", job["path"]))
                        self.q.put(("status", job["iid"],
                                   t("status.error", e=e)))
                # 全ジョブ分を束ねてダッシュボード/差分へ渡す
                self.q.put(("run_summary", agg_ngs,
                            core.Coverage.merged(cov_parts), agg_stats))
            finally:
                # 正常終了・ジョブ例外・致命的例外のいずれでも UI へ完了を通知。
                # 例外はここで消えず、finally 通過後にそのまま伝播する。
                self.q.put(("done",))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    # ------------------------------------------------------- queue polling
    def _poll_queue(self) -> None:
        try:
            while True:
                msg = self.q.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self._log(msg[1])
                elif kind == "progress":
                    _, i, n, name = msg
                    self.progress["maximum"] = n
                    self.progress["value"] = i
                    self.lbl_progress.config(text=f"{i}/{n} {name}")
                elif kind == "status":
                    _, iid, text = msg
                    if self.tree.exists(iid):
                        self.tree.set(iid, "status", text)
                elif kind == "run_summary":
                    _, ngs, coverage, run_stats = msg
                    self.last_ngs = ngs
                    self.last_coverage = coverage
                    self.last_stats = run_stats
                elif kind == "done":
                    self._show_cancel(False)
                    self.lbl_progress.config(
                        text=t("run.cancelled") if self.cancel_event.is_set()
                        else t("run.done"))
        except queue.Empty:
            pass
        self.after(self.POLL_MS, self._poll_queue)

    def _log(self, text: str) -> None:
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", text + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")


def main() -> None:
    App().mainloop()


if __name__ == "__main__":
    main()
