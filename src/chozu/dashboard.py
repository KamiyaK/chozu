# -*- coding: utf-8 -*-
"""chozu — NG/UNUSED ダッシュボードと結果差分(Tkinter・依存追加なし)

グラフは tk.Canvas に矩形と文字で直接描く。matplotlib 等は使わない
(相手先にソフトを要求せず、UI内で完結させるため)。すべての集計は
core の純関数(summarize_ngs / diff_ngs / load_ng_csv)に委ねる。
"""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont
from typing import Optional

from chozu import core, keys, theme
from chozu.i18n import t
from chozu.uihelpers import fit_text, wheel_steps

_CHART_W = 680          # キャンバス幅(px)
_ROW_H = 22             # 1バーの行高
_UNUSED_SHOWN = 5       # UNUSED を最初に出す件数(残りは「もっと見る」)
_LABEL_W = 190          # ラベル列の幅
_VAL_W = 150            # 数値表示のための右余白


def _ellipsize(s: str, n: int) -> str:
    s = str(s)
    return s if len(s) <= n else s[: n - 1] + "…"


def _pct(x: float) -> str:
    """割合の表示。1つでも欠けていれば「100.0%」とは出さない。"""
    text = f"{x * 100:.1f}%"
    return "99.9%" if text == "100.0%" and x < 1 else text


def _unused_rows(summary, n: int) -> list:
    """UNUSED の多い値。空白だけの値は、まとめて名前を付けて出す。

    そのまま出すと、ラベルの無い棒になって何のことか分からない。
    """
    counts: dict = {}
    for value, k in summary.top_unused():
        label = value if str(value).strip() else t("dash.blank_value")
        counts[label] = counts.get(label, 0) + k
    return sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[:n]


def _sheet_shares(records, total: int) -> dict:
    """項目名 → その項目が NG になったシートの割合。

    1シートに1件までと言えるときだけ出す。同じ名前の別のルールがあると、
    1シートで2件になり、件数を割っても「シートの何%」にならない。
    """
    rules: dict = {}
    count: dict = {}
    for r in records:
        if r.ng_type != "UNUSED":
            rules.setdefault(r.name, set()).add((r.section, r.pattern))
            count[r.name] = count.get(r.name, 0) + 1
    return {name: k / total for name, k in count.items()
            if len(rules[name]) == 1 and k <= total}


def _draw_bars(canvas: tk.Canvas, pairs, color: str, *, notes=None,
               colors=None) -> None:
    """横棒グラフを1枚描く。pairs=[(ラベル, 数値), ...](多い順を想定)。

    notes:  ラベル → 数値の代わりに出す文字。
    colors: ラベル → その棒だけの色。
    """
    canvas.delete("all")
    if not pairs:
        canvas.configure(height=24)
        canvas.create_text(6, 12, anchor="w", text=t("dash.none"),
                           font=("", 9))
        return
    bar_x = 4 + _LABEL_W
    bar_max = max(20, _CHART_W - bar_x - _VAL_W)
    max_v = max(v for _, v in pairs) or 1
    # ラベルは文字数ではなく実際の描画幅で切る。全角文字は半角のほぼ2倍の
    # 幅があり、文字数(20字)で切ると日本語の長い項目名・シート名がラベル
    # 列をはみ出して棒に重なっていた。
    try:
        label_font = tkfont.Font(root=canvas, font=("", 9))
        measure = label_font.measure
    except tk.TclError:
        # フォントを測れない環境でもグラフは出す。全て全角幅とみなして
        # 短めに切る(はみ出すよりは切りすぎる方がよい)。
        label_font = ("", 9)
        measure = lambda text: 12 * len(text)
    label_px = _LABEL_W - 8             # 棒との間に少し余白を残す
    for i, (lab, v) in enumerate(pairs):
        y = 4 + i * _ROW_H
        canvas.create_text(4, y + 9, anchor="w",
                           text=fit_text(" ".join(str(lab).splitlines()),
                                         label_px, measure),
                           font=label_font)
        w = int(round(bar_max * v / max_v))
        canvas.create_rectangle(bar_x, y + 2, bar_x + max(w, 1), y + 17,
                                fill=(colors or {}).get(lab, color), outline="")
        canvas.create_text(bar_x + max(w, 1) + 4, y + 9, anchor="w",
                           text=(notes or {}).get(lab)
                           or t("dash.count", n=v), font=("", 9))
    canvas.configure(height=8 + _ROW_H * len(pairs))


def _chart(parent, title: str, pairs, color: str, **kw):
    box = ttk.LabelFrame(parent, text=title)
    box.pack(fill="x", padx=8, pady=4)
    cv = tk.Canvas(box, width=_CHART_W, height=24, highlightthickness=0,
                   background="white")
    cv.pack(fill="x", padx=4, pady=4)
    _draw_bars(cv, pairs, color, **kw)
    return box, cv


class FilterPanel(ttk.LabelFrame):
    """NGレコードの絞り込みパネル(ダッシュボードと差分ビューで共用)。

    選択肢は与えられたレコードから実際に現れる値だけを出す(空振りする
    条件を並べない)。変更すると on_change が呼ばれ、呼び出し側が
    再描画する。
    """

    def __init__(self, parent, ngs, on_change, *, show_top_n: bool = True):
        super().__init__(parent, text=t("filter.title"))
        self._on_change = on_change
        self._types = core.ng_types_of(ngs)
        self._type_vars: dict[str, tk.BooleanVar] = {}
        self.section = tk.StringVar(value=t("filter.all_sections"))
        self.required = tk.StringVar(value=t("filter.req_all"))
        self.sheet = tk.StringVar(value="")
        self.top_n = tk.StringVar(value="15")

        # 1段目: NG種別(チェックボックス)
        row1 = ttk.Frame(self)
        row1.pack(fill="x", padx=6, pady=(4, 2))
        ttk.Label(row1, text=t("filter.ng_types")).pack(side="left")
        for ty in self._types:
            v = tk.BooleanVar(value=True)
            self._type_vars[ty] = v
            ttk.Checkbutton(row1, text=ty, variable=v,
                            command=self._changed).pack(side="left", padx=3)

        # 2段目: セクション / 必須任意 / 表示件数。シート名は3段目。
        # 全部を1段に並べると、最初の窓の幅では右側が隠れてしまう
        row2 = ttk.Frame(self)
        row2.pack(fill="x", padx=6, pady=(0, 2))
        row3 = ttk.Frame(self)
        row3.pack(fill="x", padx=6, pady=(0, 4))
        ttk.Label(row2, text=t("filter.section")).pack(side="left")
        sec_values = [t("filter.all_sections")] + core.sections_of(ngs)
        cb = ttk.Combobox(row2, textvariable=self.section, state="readonly",
                          width=14, values=sec_values)
        cb.pack(side="left", padx=(2, 8))
        cb.bind("<<ComboboxSelected>>", lambda _e: self._changed())

        ttk.Label(row2, text=t("filter.required")).pack(side="left")
        req_values = [t("filter.req_all"), t("filter.req_required"),
                      t("filter.req_optional")]
        cb2 = ttk.Combobox(row2, textvariable=self.required, state="readonly",
                           width=10, values=req_values)
        cb2.pack(side="left", padx=(2, 8))
        cb2.bind("<<ComboboxSelected>>", lambda _e: self._changed())

        if show_top_n:
            ttk.Label(row2, text=t("filter.top_n")).pack(side="left")
            cb3 = ttk.Combobox(row2, textvariable=self.top_n, state="readonly",
                               width=5, values=["10", "15", "30", "50"])
            cb3.pack(side="left", padx=(2, 0))
            cb3.bind("<<ComboboxSelected>>", lambda _e: self._changed())

        ttk.Label(row3, text=t("filter.sheet")).pack(side="left")
        ent = ttk.Entry(row3, textvariable=self.sheet, width=24)
        ent.pack(side="left", padx=2)
        ent.bind("<Return>", lambda _e: self._changed())
        ttk.Button(row3, text=t("filter.apply"),
                   command=self._changed).pack(side="left", padx=3)
        ttk.Button(row3, text=t("filter.reset"),
                   command=self._reset).pack(side="left")


    def _changed(self) -> None:
        self._on_change()

    def _reset(self) -> None:
        for v in self._type_vars.values():
            v.set(True)
        self.section.set(t("filter.all_sections"))
        self.required.set(t("filter.req_all"))
        self.sheet.set("")
        self._changed()

    def filter(self) -> "core.NgFilter":
        """現在の選択を core.NgFilter に変換する。"""
        chosen = {ty for ty, v in self._type_vars.items() if v.get()}
        types = None if chosen == set(self._types) else chosen
        sec = (None if self.section.get() == t("filter.all_sections")
               else self.section.get())
        req = {t("filter.req_required"): True,
               t("filter.req_optional"): False}.get(self.required.get())
        return core.NgFilter(ng_types=types, section=sec, required=req,
                             sheet_contains=self.sheet.get().strip() or None)

    def top(self) -> int:
        try:
            return int(self.top_n.get())
        except ValueError:
            return 15


class _Dashboard(tk.Toplevel):
    """NG/UNUSEDダッシュボード。coverage は直近実行時のみ(None可)。"""

    def __init__(self, parent, ngs, coverage, source_label: str,
                 stats=None):
        super().__init__(parent)
        self.title(t("dash.title"))
        self.geometry("760x800")
        self.ngs = list(ngs)
        self.coverage = coverage        # 別ファイルを開くと None になる
        self.stats = stats              # RunStats(直近実行時のみ)
        self._more_unused: set = set()  # UNUSED の残りも出している区画
        self._from_file = False         # 別のNG.csvを開いて表示しているか
        self.source_label = source_label
        self.include_opt = tk.BooleanVar(value=False)

        top = ttk.Frame(self)
        top.pack(fill="x", padx=8, pady=6)
        self.lbl_source = ttk.Label(top, text=source_label)
        self.lbl_source.pack(side="left")
        ttk.Button(top, text=t("dash.open_ngcsv"),
                   command=self._open_other).pack(side="right")
        self.btn_copy = keys.copy_button(top, self._copy_rows)
        self.btn_copy.pack(side="right", padx=6)

        # 絞り込みパネル(全グラフに一括で効く)
        self.filters = FilterPanel(self, self.ngs, self._render)
        self.filters.pack(fill="x", padx=8, pady=(0, 4))
        opts = self._opts = ttk.Frame(self)
        opts.pack(fill="x", padx=12)
        self.by_section = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text=t("dash2.by_section"),
                        variable=self.by_section,
                        command=self._render).pack(side="left")
        self.lbl_shown = ttk.Label(opts, text="")
        self.lbl_shown.pack(side="left", padx=12)

        # タブ構成。指標が増えても縦に伸び続けないよう、性質で分ける。
        #   概要   … カバレッジ・条件・NGのグラフ(絞り込みが効く)
        #   ルール … ルール別の成績(並べ替え可能な表)
        #   穴     … 取りこぼしの位置・外れシート
        self._nb = ttk.Notebook(self)
        self._nb.pack(fill="both", expand=True, padx=4, pady=4)
        tab_overview = ttk.Frame(self._nb)
        self._tab_rules = ttk.Frame(self._nb)
        self._tab_holes = ttk.Frame(self._nb)
        self._nb.add(tab_overview, text=t("dash3.tab_overview"))
        self._nb.add(self._tab_rules, text=t("dash3.tab_rules"))
        self._nb.add(self._tab_holes, text=t("dash3.tab_holes"))

        # スクロール可能な本体(グラフが縦に伸びるため)
        outer = ttk.Frame(tab_overview)
        outer.pack(fill="both", expand=True)
        self._canvas = tk.Canvas(outer, highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient="vertical",
                           command=self._canvas.yview)
        self._body = ttk.Frame(self._canvas)
        self._body.bind(
            "<Configure>",
            lambda e: self._canvas.configure(
                scrollregion=self._canvas.bbox("all")))
        self._canvas.create_window((0, 0), window=self._body, anchor="nw")
        self._canvas.configure(yscrollcommand=sb.set)
        self._canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # マウスホイールで概要タブを上下に動かす。Canvas は既定ではホイールに
        # 反応しないので、スクロールバーを掴むしかなかった。ウィンドウに
        # 結び付けておけば、グラフの上でもどの部品の上でも効く。
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.bind(seq, self._on_wheel, add="+")

        self._render()
        self._render_rules_tab()
        self._render_holes_tab()

        keys.bind_keys(self, {
            "open": (self._open_other, "keys.dash_open"),
            "copy": (lambda: self.btn_copy.invoke(), "keys.dash_copy"),
            "stop": (self.destroy, "keys.close"),
        }, scroll=True)
        keys.bind_scroll(self, self._scroll_target)
        self.focus_set()                # 開いてすぐキーが効くように

    def _scroll_target(self):
        """キーで動かす相手。今のタブの、いちばん上にある一覧。"""
        tab = self._nb.index(self._nb.select())
        if tab == 0:
            return self._canvas
        name = "_rules_tv" if tab == 1 else "_spots_tv"
        view = getattr(self, name, None)
        # 集計の無い結果に切り替えると、前の表は消えている
        return view if view is not None and view.winfo_exists() else None

    def _on_wheel(self, event) -> None:
        """マウスホイールで概要タブをスクロールする。

        ルール/取りこぼしタブの表は自前でホイールに反応するので、概要タブを
        表示しているときだけ動かす(裏で概要がずれないように)。
        """
        if self._nb.index(self._nb.select()) != 0:
            return
        steps = wheel_steps(delta=getattr(event, "delta", 0),
                            button=getattr(event, "num", 0))
        if not steps:
            return
        first, last = self._canvas.yview()
        if first <= 0.0 and last >= 1.0:
            return                      # 全体が見えているときは動かさない
        self._canvas.yview_scroll(steps, "units")

    def _clear_body(self) -> None:
        for w in self._body.winfo_children():
            w.destroy()

    def _render(self) -> None:
        self._clear_body()
        self._copy: list = []           # 概要タブのコピー用(行のリスト)
        if not self.ngs and self.coverage is None:
            ttk.Label(self._body, text=t("dash.no_data")).pack(
                padx=12, pady=12)
            return
        # 絞り込みは集計の前にかける。全グラフが同じ枠で揃う。
        shown = self.filters.filter().apply(self.ngs)
        top_n = self.filters.top()
        self.lbl_shown.config(text=t("filter.shown", n=len(shown), total=len(self.ngs)))
        self._render_coverage()
        self._render_all_clear()
        self._render_conditions()
        if self.by_section.get():
            self._render_by_section(shown, top_n)
        else:
            self._render_charts(self._body, shown, top_n)

    # ------------------------------------------------------ ルール別の成績
    def _render_rules_tab(self) -> None:
        """ルール別の成績を、並べ替え可能な表で出す。

        ルールが100を超えるとグラフでは読めなくなるため、この規模では
        1行1ルールの表の方が分析に向く。上部に「効いていないルール」を
        先に出し、埋もれないようにしている。
        """
        for w in self._tab_rules.winfo_children():
            w.destroy()
        st = self.stats
        if st is None or not st.rules:
            ttk.Label(self._tab_rules, text=t(self._no_stats_key()),
                      wraplength=520).pack(padx=12, pady=12, anchor="w")
            return

        # --- 要注意のルールを先に(件数グラフでは埋もれるもの) ---
        # 概要タブと同じ「見出し付きの箱」に揃える(_chart と同じ余白)。
        warn = ttk.LabelFrame(self._tab_rules, text=t("dash3.warn_box"))
        warn.pack(fill="x", padx=8, pady=4)
        dead = st.dead_rules()
        amb = st.ambiguous_rules()
        const = st.constant_rules()
        if dead:
            ttk.Label(warn, foreground=theme.BAD, font=("", 10, "bold"),
                      text=f"{t('mark.bad')} "
                           + t("dash3.dead_head", n=len(dead))).pack(anchor="w")
            ttk.Label(warn, foreground=theme.BAD, text=t("dash3.dead_hint"),
                      wraplength=700).pack(anchor="w", padx=12)
            for r in dead[:8]:
                ttk.Label(warn, text=t("dash3.dead_line",
                                       name=r.display_name, pattern=r.pattern)).pack(
                    anchor="w", padx=24)
        if amb:
            ttk.Label(warn, foreground=theme.WARN, font=("", 10, "bold"),
                      text=f"{t('mark.warn')} "
                           + t("dash3.amb_head", n=len(amb))).pack(
                anchor="w", pady=(6, 0))
            ttk.Label(warn, foreground=theme.WARN, text=t("dash3.amb_hint"),
                      wraplength=700).pack(anchor="w", padx=12)
            for r in amb[:8]:
                ttk.Label(warn, text=t("dash3.amb_line",
                                       name=r.display_name, many=r.cand_many,
                                       sheets=r.sheets, mx=r.cand_max,
                                       ex=", ".join(r.multi_sheets[:3]))).pack(
                    anchor="w", padx=24)
        if const:
            ttk.Label(warn, foreground=theme.SAME, font=("", 10, "bold"),
                      text=f"{t('mark.same')} "
                           + t("dash3.const_head", n=len(const))).pack(
                anchor="w", pady=(6, 0))
            ttk.Label(warn, foreground=theme.SAME, text=t("dash3.const_hint"),
                      wraplength=700).pack(anchor="w", padx=12)
            for r in const[:8]:
                v = r.top_values(1)[0][0] if r.top_values(1) else ""
                ttk.Label(warn, text=t("dash3.const_line",
                                       name=r.display_name, value=_ellipsize(v, 30))
                          ).pack(anchor="w", padx=24)

        if not (dead or amb or const):
            # 問題が無ければ箱ごと畳む(空の箱は概要タブに無い見た目)
            ttk.Label(warn, text=t("dash3.warn_none"),
                      foreground=theme.GOOD).pack(anchor="w", padx=8, pady=4)

        # --- 全ルールの表(列見出しクリックで並べ替え) ---
        cols = ("mark", "section", "name", "hit", "fill", "candmax", "values",
                "pattern")
        box = ttk.LabelFrame(self._tab_rules, text=t("dash3.table_box"))
        box.pack(fill="both", expand=True, padx=8, pady=4)
        ttk.Label(box, text=t("dash3.table_note"),
                  foreground=theme.NOTE).pack(anchor="w", padx=4, pady=(2, 0))
        tv = self._rules_tv = ttk.Treeview(box, columns=cols, show="headings",
                                          height=18)
        widths = {"mark": 110, "section": 90, "name": 130, "hit": 70, "fill": 70,
                  "candmax": 60, "values": 60, "pattern": 150}
        for c in cols:
            tv.heading(c, text=t(f"dash3.col_{c}"),
                       command=lambda cc=c: self._sort_rules(cc))
            tv.column(c, width=widths[c],
                      anchor="e" if c in ("hit", "fill", "candmax", "values")
                      else "w")
        sb = ttk.Scrollbar(box, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", pady=4)
        tv.pack(fill="both", expand=True, padx=4, pady=4)
        tv.tag_configure("dead", background=theme.ROW_BAD)
        tv.tag_configure("amb", background=theme.ROW_WARN)
        self._rules_sort = ("hit", False)
        self._fill_rules_table()

    def _fill_rules_table(self) -> None:
        tv = self._rules_tv
        tv.delete(*tv.get_children())
        for r in self._sorted_rules():
            tags = ("dead",) if r.is_dead() else (
                ("amb",) if r.is_ambiguous() else ())
            tv.insert("", "end", tags=tags, values=(
                self._rule_mark(r), r.section_name, r.display_name,
                f"{r.hit_rate() * 100:.0f}%", f"{r.fill_rate() * 100:.0f}%",
                r.cand_max, r.distinct_values(), _ellipsize(r.pattern, 40)))

    def _sorted_rules(self) -> list:
        key, reverse = self._rules_sort
        rows = self.stats.rule_list()

        def sort_key(r):
            return {
                # 印の付いたものを、重い順に(降順で先頭に来る)
                "mark": (r.is_dead(), r.is_ambiguous(), r.is_constant()),
                "section": (r.section, r.name),
                "name": r.name,
                "hit": r.hit_rate(),
                "fill": r.fill_rate(),
                "candmax": r.cand_max,
                "values": r.distinct_values(),
                "pattern": r.pattern,
            }[key]

        rows.sort(key=sort_key, reverse=reverse)
        return rows

    @staticmethod
    def _rule_mark(r) -> str:
        """表の印。行の色が見分けられなくても、これだけで分かるようにする。"""
        if r.is_dead():
            return f"{t('mark.bad')} {t('dash3.mark_dead')}"
        if r.is_ambiguous():
            return f"{t('mark.warn')} {t('dash3.mark_amb')}"
        if r.is_constant():
            return f"{t('mark.same')} {t('dash3.mark_const')}"
        return ""

    # ------------------------------------------------------------ コピー
    def _copy_rows(self) -> list:
        """今のタブの中身を、切り詰めずに表の行にする。"""
        tab = self._nb.index(self._nb.select())
        if tab == 0:
            return self._copy
        st = self.stats
        if st is None:
            return []
        if tab == 1:
            cols = self._rules_tv["columns"] if st.rules else ()
            return [[t(f"dash3.col_{c}") for c in cols]] + [
                [self._rule_mark(r), r.section_name, r.display_name,
                 f"{r.hit_rate() * 100:.0f}%", f"{r.fill_rate() * 100:.0f}%",
                 r.cand_max, r.distinct_values(), r.pattern]
                for r in self._sorted_rules()] if cols else []
        return ([[t("dash3.spots_head")],
                 [t(f"dash3.col_{c}")
                  for c in ("cell", "count", "label", "samples")]]
                + [[sp.a1, sp.count, sp.label_hint, " / ".join(sp.samples)]
                   for sp in st.top_unused_spots(100)]
                + [[], [t("dash3.outlier_head")],
                   [t(f"dash3.col_{c}")
                    for c in ("sheets", "n", "share", "missing")]]
                + [[", ".join(sheets), n, f"{share * 100:.1f}%", ", ".join(sig)]
                   for sheets, sig, n, share in st.outlier_sheets()[:50]])

    def _sort_rules(self, col: str) -> None:
        key, reverse = self._rules_sort
        # 同じ列を再クリックしたら昇降を反転。数値列は多い順から見たいので
        # 初回は降順、文字列列は昇順で始める。
        if key == col:
            reverse = not reverse
        else:
            reverse = col in ("mark", "hit", "fill", "candmax", "values")
        self._rules_sort = (col, reverse)
        self._fill_rules_table()

    # ------------------------------------------------------ 取りこぼしの穴
    def _ran_without_stats(self) -> bool:
        """実行はされたが分析用の集計が無かったか。

        NG/カバレッジは届いているのに集計だけ無い場合、原因は「未実行」では
        なく集計を切って実行したこと ―― 案内を分けないと原因が分からない。
        """
        return self.stats is None and (bool(self.ngs)
                                       or self.coverage is not None)

    def _no_stats_key(self) -> str:
        """集計が無いときに出す案内文のキー。理由ごとに文言を分ける。"""
        if self._from_file:
            return "dash3.from_file"    # 別のNG.csvを表示中(集計は含まれない)
        # 未実行なのか、実行はしたが集計を切っていたのかで対処が違う。
        return ("dash3.stats_off" if self._ran_without_stats()
                else "dash3.needs_run")

    def _render_holes_tab(self) -> None:
        """同じ位置で繰り返し取りこぼされているセルと、外れシート。"""
        for w in self._tab_holes.winfo_children():
            w.destroy()
        st = self.stats
        if st is None:
            ttk.Label(self._tab_holes, text=t(self._no_stats_key()),
                      wraplength=520).pack(padx=12, pady=12, anchor="w")
            return

        # 概要タブと同じ「見出し付きの箱」に揃える。
        box = ttk.LabelFrame(self._tab_holes, text=t("dash3.spots_head"))
        box.pack(fill="both", expand=True, padx=8, pady=4)
        ttk.Label(box, text=t("dash3.spots_hint"),
                  foreground=theme.NOTE, wraplength=700).pack(anchor="w",
                                                          padx=4, pady=(2, 0))
        cols = ("cell", "count", "label", "samples")
        tv = ttk.Treeview(box, columns=cols, show="headings", height=10)
        for c, w in (("cell", 70), ("count", 70), ("label", 160),
                     ("samples", 320)):
            tv.heading(c, text=t(f"dash3.col_{c}"))
            tv.column(c, width=w, anchor="e" if c == "count" else "w")
        sb = ttk.Scrollbar(box, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", pady=4)
        tv.pack(fill="both", expand=True, padx=4, pady=4)
        for sp in st.top_unused_spots(100):
            tv.insert("", "end", values=(
                sp.a1, sp.count, _ellipsize(sp.label_hint, 24),
                _ellipsize(" / ".join(sp.samples), 60)))
        self._spots_tv = tv

        obox = ttk.LabelFrame(self._tab_holes, text=t("dash3.outlier_head"))
        obox.pack(fill="both", expand=True, padx=8, pady=4)
        ttk.Label(obox, text=t("dash3.outlier_hint"),
                  foreground=theme.NOTE, wraplength=700).pack(anchor="w",
                                                          padx=4, pady=(2, 0))
        ocols = ("sheets", "n", "share", "missing")
        otv = ttk.Treeview(obox, columns=ocols, show="headings", height=8)
        for c, w in (("sheets", 180), ("n", 60), ("share", 70),
                     ("missing", 380)):
            otv.heading(c, text=t(f"dash3.col_{c}"))
            otv.column(c, width=w, anchor="e" if c in ("n", "share") else "w")
        osb = ttk.Scrollbar(obox, orient="vertical", command=otv.yview)
        otv.configure(yscrollcommand=osb.set)
        osb.pack(side="right", fill="y", pady=4)
        otv.pack(fill="both", expand=True, padx=4, pady=4)
        for sheets, sig, n, share in st.outlier_sheets()[:50]:
            otv.insert("", "end", values=(
                _ellipsize(", ".join(sheets), 28), n,
                f"{share * 100:.1f}%",
                _ellipsize(", ".join(sig), 70) or t("dash.none")))
        self._outlier_tv = otv

    def _render_conditions(self) -> None:
        """条件(when)ごとの成立状況。設定が実態に合っているかの点検用。

        「一度も成立していない」条件は、条件式が実データと合っていないか、
        引き金ルールが読めていない可能性が高い。どちらなのかを分けて出す。
        """
        cov = self.coverage
        conds = getattr(cov, "conditions", ()) if cov is not None else ()
        if not conds:
            return
        box = ttk.LabelFrame(self._body, text=t("dash2.conditions"))
        box.pack(fill="x", padx=8, pady=4)
        for c in conds:
            line = t("dash2.cond_line" if c.missing
                     else "dash2.cond_line_found").format(
                name=c.name, rate=f"{c.hold_rate() * 100:.0f}",
                holds=c.holds, fails=c.fails, missing=c.missing)
            lbl = ttk.Label(box, text=line)
            lbl.pack(anchor="w", padx=8, pady=1)
            if c.holds == 0:
                # 一度も成立していない = 設定が効いていない疑い
                lbl.configure(foreground=theme.BAD,
                              text=f"{t('mark.bad')} {line}")
            elif c.missing:
                lbl.configure(foreground=theme.WARN,
                              text=f"{t('mark.warn')} {line}")
            self._copy.append([line])

    def _has_ng(self) -> bool:
        return any(n.ng_type != "UNUSED" for n in self.ngs)

    def _render_charts(self, parent, records, top_n: int,
                       section: str = "") -> None:
        """1まとまり分のグラフを描く。NG と UNUSED は別の枠にする。

        UNUSED は NG より何倍も多いのがふつうで、同じグラフに並べると
        NG の棒が見えないほど短くなる。
        """
        s = core.summarize_ngs(records)
        types = [(ty, n) for ty, n in s.type_counts() if ty != "UNUSED"]
        # 実行全体で NG が無いなら、空のグラフを3枚並べない。絞り込みで
        # 0件になっただけのときは、NG が無いと誤解しないよう枠は残す。
        if types or (self._has_ng() and not section):
            labels = {ty: t(f"dash.type_{ty}") for ty, _ in types}
            self._add_chart(
                parent, t("dash.by_type", n=sum(n for _, n in types)),
                [(labels[ty], n) for ty, n in types], theme.BAR_TYPE,
                colors={labels[ty]: theme.BAR_TYPE_OPT for ty in labels
                        if ty in ("NG11", "NG12")})
            items = s.top_items(top_n)
            self._add_chart(parent, t("dash.by_item"), items, theme.BAR_ITEM,
                            notes=self._item_notes(records, items))
            self._add_chart(parent, t("dash.by_sheet"), s.top_sheets(top_n),
                            theme.BAR_SHEET)
        self._render_unused(parent, s, top_n, section)

    def _add_chart(self, parent, title, pairs, color, **kw):
        # 画面では切り詰める長い名前も、コピーでは全文にする
        self._copy += [[], [title], *([lab, n] for lab, n in pairs)]
        return _chart(parent, title, pairs, color, **kw)

    def _item_notes(self, records, items) -> dict:
        """項目別の棒に添える「3件(シートの 75%)」。

        開いた NG.csv には全シート数が無く、シート名で絞っているあいだは
        分母が合わない。どちらも件数だけにする。
        """
        cov = self.coverage
        if (cov is None or not cov.sheets_total
                or self.filters.filter().sheet_contains):
            return {}
        shares = _sheet_shares(records, cov.sheets_total)
        return {name: t("dash.count_share", n=n,
                        p=max(1, min(99, round(shares[name] * 100)))
                        if shares[name] < 1 else 100)
                for name, n in items if name in shares}

    def _render_unused(self, parent, summary, top_n: int,
                       section: str) -> None:
        """UNUSED の枠。まず5件だけ出し、残りはボタンで開く。"""
        total = summary.by_type.get("UNUSED", 0)
        if not total:
            return
        rows = _unused_rows(summary, top_n)
        box, cv = self._add_chart(parent, t("dash.unused", n=total), rows,
                                  theme.BAR_UNUSED)
        if len(rows) <= _UNUSED_SHOWN:
            return
        btn = ttk.Button(box)
        btn.pack(anchor="w", padx=4, pady=(0, 4))

        def draw() -> None:
            more = section in self._more_unused
            _draw_bars(cv, rows if more else rows[:_UNUSED_SHOWN],
                       theme.BAR_UNUSED)
            btn.config(text=t("dash.less" if more else "dash.more"))

        def toggle() -> None:
            self._more_unused ^= {section}
            draw()

        btn.config(command=toggle)
        self.btn_more = btn
        draw()

    def _render_all_clear(self) -> None:
        """必須の NG が1件も無いことを、はっきり伝える。

        絞り込みの結果ではなく全体で判断する。絞り込んで0件になっただけの
        ときに「ありません」と出すと、見落としになる。
        """
        cov = self.coverage
        if cov is not None and (not cov.sheets_total
                                or cov.sheets_clean < cov.sheets_total):
            return
        if any(n.ng_type in ("NG1", "NG2") for n in self.ngs):
            return
        head = f"{t('mark.good')} {t('dash.all_clear')}"
        unused = sum(n.ng_type == "UNUSED" for n in self.ngs)
        box = self._all_clear = tk.Frame(
            self._body, background=theme.BOX_GOOD, highlightthickness=1,
            highlightbackground=theme.GOOD)
        box.pack(fill="x", padx=8, pady=6)
        tk.Label(box, text=head, font=("", 13, "bold"),
                 foreground=theme.GOOD, background=theme.BOX_GOOD).pack(
            anchor="w", padx=8, pady=(6, 2 if unused else 6))
        self._copy.append([head])
        if unused:
            tk.Label(box, text=t("dash.all_clear_unused", n=unused),
                     background=theme.BOX_GOOD, foreground="black",
                     justify="left", wraplength=640).pack(
                anchor="w", padx=8, pady=(0, 6))

    def _render_by_section(self, records, top_n: int) -> None:
        """セクション(区画)ごとにグラフ一式を分けて描く。

        帳票の区画ごとに弱いところが違うため、まとめて見るより
        「どの区画が崩れているか」が分かりやすい。区画の並びは
        セクション名の昇順で決定論的。
        """
        groups: dict[str, list] = {}
        for n in records:
            groups.setdefault(str(n.section), []).append(n)
        if not groups:
            ttk.Label(self._body, text=t("dash.none")).pack(padx=12, pady=8)
            return
        for sec in sorted(groups):
            recs = groups[sec]
            box = ttk.LabelFrame(
                self._body,
                text=f"{t('dash2.section_head', name=sec)} "
                     f"{t('dash2.section_count', n=len(recs))}")
            box.pack(fill="x", padx=6, pady=6)
            self._copy += [[], [t("dash2.section_head", name=sec)]]
            self._render_charts(box, recs, top_n, sec)

    def _render_coverage(self) -> None:
        box = ttk.LabelFrame(self._body, text=t("dash.coverage"))
        box.pack(fill="x", padx=8, pady=6)
        cov = self.coverage
        if cov is None:
            ttk.Label(box, text=t("dash.na")).pack(anchor="w", padx=8, pady=4)
            return

        ttk.Label(box, text=f"{t('dash.clean_rate')} {_pct(cov.clean_rate())}",
                  font=("", 16, "bold")).pack(anchor="w", padx=8, pady=(4, 0))
        ttk.Label(box, text=t("dash.sheets_line").format(
            clean=cov.sheets_clean, total=cov.sheets_total)).pack(
            anchor="w", padx=8)

        row = ttk.Frame(box)
        row.pack(fill="x", padx=8, pady=(4, 6))
        self.lbl_fill = ttk.Label(row, foreground=theme.NOTE)
        self.lbl_fill.pack(side="left")
        ttk.Checkbutton(row, text=t("dash.include_optional"),
                        variable=self.include_opt,
                        command=self._update_fill).pack(side="left", padx=12)
        self._update_fill()
        self._copy += [[t("dash.clean_rate"), _pct(cov.clean_rate()),
                        cov.sheets_clean, cov.sheets_total],
                       [t("dash.fill_rate"), _pct(cov.fill_rate()),
                        cov.req_filled, cov.req_total]]

    def _update_fill(self) -> None:
        cov = self.coverage
        if cov is None:
            return
        inc = self.include_opt.get()
        self.lbl_fill.config(text=t(
            "dash.fill_line",
            name=t("dash.fill_rate_all" if inc else "dash.fill_rate"),
            rate=_pct(cov.fill_rate(include_optional=inc)),
            filled=cov.req_filled + (cov.opt_filled if inc else 0),
            total=cov.req_total + (cov.opt_total if inc else 0)))

    def _open_other(self) -> None:
        p = filedialog.askopenfilename(
            parent=self, title=t("dash.open_ngcsv"),
            filetypes=[("CSV", "*.csv"), (t("dialog.filter_all"), "*.*")])
        if not p:
            return
        try:
            ngs = core.load_ng_csv(p)
        except Exception as e:
            # 読めないファイルを選んでも、何も起きないまま終わらせない
            # (GUI起動時はコンソールが無く、例外はどこにも表示されない)。
            messagebox.showerror(t("dialog.error"),
                                 t("dash.open_failed", name=Path(p).name, e=e),
                                 parent=self)
            return
        self.ngs = ngs
        self.coverage = None            # ファイルからは充足率を出せない
        # ルール別の成績・取りこぼしの位置は直近の実行の集計で、開いた
        # ファイルのものではない。残すと、概要タブ(開いたファイル)と他の
        # タブ(前回の実行)で出どころの違う内容が並んでしまう。
        self.stats = None
        self._from_file = True
        self._more_unused.clear()
        self.lbl_source.config(text=t("dash.source_file", name=Path(p).name))
        # 種別・セクションの選択肢は読み込んだ内容で作り直す
        new_panel = FilterPanel(self, self.ngs, self._render)
        new_panel.pack(fill="x", padx=8, pady=(0, 4), before=self._opts)
        self.filters.destroy()
        self.filters = new_panel
        self._render()
        self._render_rules_tab()
        self._render_holes_tab()


def open_dashboard(parent, ngs, coverage=None,
                   source_label: Optional[str] = None,
                   stats=None) -> "_Dashboard":
    return _Dashboard(parent, ngs, coverage,
                      source_label or t("dash.source_run"), stats=stats)


class _DiffView(tk.Toplevel):
    def __init__(self, parent, diff: "core.NgDiff"):
        super().__init__(parent)
        self.title(t("diff.title"))
        self.geometry("680x620")
        self.diff = diff

        top = ttk.Frame(self)
        top.pack(fill="x", padx=10, pady=(8, 2))
        self.lbl_summary = ttk.Label(top, font=("", 11, "bold"))
        self.lbl_summary.pack(side="left")
        self.btn_copy = keys.copy_button(top, self._copy_rows)
        self.btn_copy.pack(side="right")
        ttk.Label(self, text=t("diff.same_set_note"),
                  foreground=theme.NOTE).pack(anchor="w", padx=10)
        if diff.source_note:
            self.lbl_source_note = ttk.Label(
                self, foreground=theme.WARN, wraplength=640,
                text=f"{t('mark.warn')} {t(f'diff.{diff.source_note}')}")
            self.lbl_source_note.pack(anchor="w", padx=10)

        # 絞り込みは悪化/改善の両リストに効く。件数(サマリー)も連動する。
        both = list(diff.regressions) + list(diff.fixes)
        self.filters = FilterPanel(self, both, self._render, show_top_n=False)
        self.filters.pack(fill="x", padx=10, pady=6)

        self._body = ttk.Frame(self)
        self._body.pack(fill="both", expand=True)
        self._render()
        keys.bind_keys(self, {
            "copy": (lambda: self.btn_copy.invoke(), "keys.diff_copy"),
            "stop": (self.destroy, "keys.close"),
        }, scroll=True)
        keys.bind_scroll(self, lambda: self._first_list)
        self.focus_set()                # 開いてすぐキーが効くように

    def _render(self) -> None:
        for w in self._body.winfo_children():
            w.destroy()
        f = self.filters.filter()
        regs = f.apply(self.diff.regressions)
        fixes = f.apply(self.diff.fixes)
        self._shown = ((t("diff.regressions"), regs), (t("diff.fixes"), fixes))
        # 継続(common)は明細を持たないため、絞り込み対象外として総数を出す
        self.lbl_summary.config(text=t("diff.summary").format(
            reg=len(regs), fix=len(fixes), common=self.diff.common_count))
        self._first_list = self._list(t("diff.regressions"), regs,
                                      theme.BAD)
        self._list(t("diff.fixes"), fixes, theme.GOOD)

    def _copy_rows(self) -> list:
        rows = [[self.lbl_summary.cget("text")]]
        for title, records in self._shown:
            rows += [[], [title, len(records)],
                     *([core.sheet_label(n), n.name, n.ng_type, n.pattern]
                       for n in records)]
        return rows

    def _list(self, title, records, color) -> tk.Text:
        head = ttk.Label(self._body, text=f"{title}  ({len(records)})",
                         foreground=color)
        box = ttk.LabelFrame(self._body, labelwidget=head)
        box.pack(fill="both", expand=True, padx=10, pady=6)
        lb = tk.Text(box, height=8, wrap="none", font=("Consolas", 9))
        sb = ttk.Scrollbar(box, command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        lb.pack(fill="both", expand=True)
        if not records:
            lb.insert("end", t("diff.none") + "\n")
        for n in records:
            lb.insert("end", t("diff.row").format(
                sheet=core.sheet_label(n), name=n.name or "-", ng=n.ng_type,
                pattern=n.pattern) + "\n")
        lb.configure(state="disabled")
        keys.make_readable(lb)
        return lb


def open_diff(parent, current_ngs, other_path) -> "_DiffView":
    other = core.load_ng_csv(other_path)
    diff = core.diff_ngs(other, current_ngs)   # other(過去)→current(今)
    return _DiffView(parent, diff)
