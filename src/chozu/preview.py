# -*- coding: utf-8 -*-
"""chozu preview — 抽出プレビュー(設定デバッガ)

1シートの抽出過程を色分けした自己完結HTML(サーバ不要)として出力する。
メール添付を想定してサイズを切り詰めてある(ツールチップ文はJSで動的生成し、
セルには短い属性のみ埋め込む)。

使い方:
    python chozu_preview.py 入力.xlsx SPEC --toml 設定.toml --sheet SHEET -o out.html
    python chozu_preview.py 入力.xlsx SPEC --all -o-dir out/preview   # 全シート
    python chozu_preview.py 入力.xlsx SPEC --ng  -o-dir out/preview   # NGシートのみ

ニアミス提案(--suggest)は既定で無効。文字列類似度による推定のため
適合率が高くなく、設定を作り込む場面でのみ有効化する。

色の意味:
    帯色   … セクション見出し行 / 青枠 … ランドマーク(太=採用, 点線=候補)
    緑     … 抽出された値 / 赤 … NG2(必須)の空振り参照先
    淡い赤 … NG12(任意)の空振り参照先
    黄     … 未使用(missing_info1行き) / 灰 … ignore_words該当
    右上の紫の三角 … 値の申告(ValueNotice)。背景色・枠とは独立
操作:
    右のルールをクリック → 関連セルを強調表示
    シートの何もない場所クリック / Esc → 解除
"""

from __future__ import annotations

import argparse
import difflib
import hashlib
import html
import json
import logging
import multiprocessing
import os
import re
from concurrent.futures import ProcessPoolExecutor, wait
from pathlib import Path
from typing import Optional

from chozu import core, theme
from chozu.i18n import t
from chozu.i18n import tr

logger = logging.getLogger("chozu")

SECTION_COLORS = ["#8ecae6", "#ffb703", "#90be6d", "#f28482",
                  "#b8b8ff", "#f9c74f", "#43aa8b", "#c9ada7"]
_MODE_KEY = {0: "date", 1: "text", 2: "format", 3: "format", 4: "range"}


def _mode_label(mode: int, lang: Optional[str] = None) -> str:
    return t(f"preview.mode_{_MODE_KEY[mode]}", lang=lang)

# 短縮CSSクラス: v=値 x=NG2参照先 u=未使用 e=除外 h=候補 H=採用
CSS = ("*{box-sizing:border-box}body{font-family:'Yu Gothic UI',Meiryo,"
 "sans-serif;margin:0;display:flex;height:100vh}#g{flex:1;overflow:auto;"
 "padding:10px}#s{width:400px;overflow:auto;border-left:2px solid #ccc;"
 "padding:8px;background:#fafafa;font-size:12px}table{border-collapse:"
 "collapse;font-size:11px}td,th{border:1px solid #d8d8d8;padding:1px 4px;"
 "min-width:26px;max-width:250px;overflow:hidden;white-space:nowrap;"
 "text-overflow:ellipsis;vertical-align:top}th{background:#f0f0f0;"
 "font-weight:normal;color:#888;position:sticky}thead th{top:0;z-index:2}"
 "tbody th{left:0;z-index:1}"
 # 背景は印刷でも残す(ブラウザは既定で背景を消すので、斜線も色も無くなる)
 "td,.lg span{print-color-adjust:exact;-webkit-print-color-adjust:exact}"
 f".v{{background:{theme.CELL_VALUE}}}.x{{background:{theme.CELL_NG2}}}"
 # xo=任意NG(NG12)の参照先。必須(NG2)より淡く、斜線もまばらにして、
 # 「同種の空振りだが任意なので対処は必須でない」ことを区別する。
 f".xo{{background:{theme.CELL_NG12}}}.u{{background:{theme.CELL_UNUSED}}}"
 # 斜線の上に文字が乗っても読めるように、白くふちどる
 ".x,.xo{text-shadow:" + ",".join(["0 0 2px #fff"] * 6) + "}"
 f".e{{background:{theme.CELL_IGNORED};color:#666}}"
 ".stamp{font-size:11px;color:#666;margin:2px 0 6px;word-break:break-all}"
 ".sub{margin-left:12px;color:#444}"
 ".h{outline:2px dashed #1d6fb8;outline-offset:-2px}"
 ".H{outline:3px solid #1d6fb8;outline-offset:-3px}"
 ".nm{outline:2px dotted #e07000;outline-offset:-2px}"
 # 値の申告: 右上の紫の三角。枠(ランドマーク/ニアミス/選択)や背景色とは
 # 別の形・別の色にして、重なっても意味がぶつからないようにする。
 ".nt{position:relative}.nt::after{content:'';position:absolute;top:0;"
 "right:0;z-index:3;border-style:solid;border-width:0 12px 12px 0;"
 "border-color:transparent #8a2be2 transparent transparent;"
 "filter:drop-shadow(0 0 1px #fff)}"
 ".ntc{color:#8a2be2;font-weight:bold}"
 ".nk{display:inline-block;margin:2px 4px 0 0;padding:0 5px;border-radius:3px;"
 "background:#f1e6fb;color:#5b1a9e;font-family:Consolas,monospace;"
 "font-size:11px;cursor:pointer;border:1px solid #c9a6ee}"
 ".nk:hover{background:#e3cff7}.dim{opacity:.25}.focus{box-shadow:0 0 0 3px #e63946 inset;"
 "opacity:1!important}.bd td,.bd th{border-top:3px solid #333}"
 "#s h2{font-size:14px;margin:6px 0 4px}"
 ".r{border:1px solid #ddd;border-radius:4px;margin:4px 0;padding:4px 6px;"
 "background:#fff;cursor:pointer}.r:hover{border-color:#1d6fb8}"
 ".r.sel{border:2px solid #e63946}.r .p{font-family:Consolas,monospace;"
 "color:#1d6fb8}.r b{font-weight:bold}"
 ".ok{color:#2a9d2a;font-weight:bold}.n1{color:#c1121f;font-weight:bold}"
 ".n2{color:#e07000;font-weight:bold}.no{color:#999}"
 ".cond{color:#7048c0;font-size:10px}"
 ".vt{font-family:Consolas,monospace;background:#eef;padding:0 3px;"
 "word-break:break-all;white-space:pre-wrap}"
 ".lg span{display:inline-block;padding:1px 8px;margin:2px;"
 "border:1px solid #999;border-radius:3px}#hint{color:#666}"
 ".sum{margin:4px 0 8px;font-size:13px}"
 "details{margin-top:8px}summary{border-radius:3px;padding:4px 8px;cursor:pointer}"
 "@media(max-width:900px){body{flex-direction:column;height:auto}"
 "#s{width:100%;border-left:none;border-top:2px solid #ccc}}")

# data-r="ルールid+役割" 役割: c=候補 C=採用 v=値 x=NG2参照先
# ROLE/UNUSED_MSG/IGNORED_MSG/RAW_PREFIX は言語ごとに render_preview が
# 埋め込む(t() で解決した文言をJSへ渡す。JS側にi18n実装を持たない)。
JS = ("const RL=%s;const ROLE=%s;const RAWP=%s;const UNU=%s;const IGN=%s;"
 "const COPY=%s;const COPIED=%s;const NTL=%s;const NX={};"
 # 申告セルへ順に移動する(クリックのたびに次へ)。kind 省略時は全種別。
 "function nx(ev,i,k){ev.stopPropagation();sel(i);const L=[...document"
 ".querySelectorAll('td[data-nk]')].filter(e=>e.dataset.nk.split(' ')"
 ".some(t=>(i===null||t.startsWith(i+':'))&&(!k||t.endsWith(':'+k))));"
 "if(!L.length)return;"
 "const key=i+':'+k;NX[key]=((NX[key]??-1)+1)%%L.length;const td=L[NX[key]];"
 "td.classList.remove('dim');td.classList.add('focus');"
 "td.scrollIntoView({block:'center',inline:'center'})}"
 "function sel(i){document.querySelectorAll('.r').forEach(e=>"
 "e.classList.remove('sel'));document.querySelectorAll('td').forEach(e=>{"
 "e.classList.remove('focus');e.classList.remove('dim')});if(i===null)"
 "return;document.getElementById('r'+i).classList.add('sel');"
 "document.querySelectorAll('td[data-r]').forEach(e=>{"
 "const ok=e.dataset.r.split(' ').some(t=>parseInt(t)===i);"
 "if(ok)e.classList.add('focus');else e.classList.add('dim')})}"
 "document.addEventListener('keydown',e=>{if(e.key==='Escape')sel(null)});"
 "document.getElementById('g').addEventListener('click',e=>{"
 "const td=e.target.closest('td');if(!td||!td.dataset.r)sel(null)});"
 "document.getElementById('g').addEventListener('mouseover',e=>{"
 "const td=e.target.closest('td');if(!td||td.dataset.t)return;"
 "td.dataset.t='1';const L=[];if(td.dataset.o)L.push(RAWP+td.dataset.o);"
 "(td.dataset.r||'').split(' ').forEach(t=>{if(!t)return;"
 "const m=t.match(/^(\\d+)(\\w)$/);if(!m)return;const r=RL[+m[1]];"
 "L.push(ROLE[m[2]]+': ['+r.n+'] '+r.p+' ('+r.m+')')});"
 "if(td.classList.contains('u'))L.push(UNU);"
 "if(td.classList.contains('e'))L.push(IGN);"
 "if(td.dataset.nn)L.push(NTL+':\\n'+td.dataset.nn);"
 "if(L.length)td.title=L.join('\\n')});"
 "function cpy(b){navigator.clipboard.writeText(b.dataset.p).then(()=>{"
 "b.textContent=COPIED;setTimeout(()=>b.textContent=COPY,1200)})}")


def _esc(s) -> str:
    return html.escape(str(s), quote=True)


def _visible(s) -> str:
    """タブ・全角空白・改行を見える形にする(申告のツールチップ用)。"""
    return (str(s).replace("\t", "\\t").replace("\u3000", "\\u3000")
            .replace("\r", "\\r").replace("\n", "\\n"))


def _notice_order(kind: str) -> int:
    try:
        return core.NOTICE_KINDS.index(kind)
    except ValueError:
        return len(core.NOTICE_KINDS)


def _notice_desc(kind: str, lang: Optional[str]) -> str:
    key = f"preview.notice_kind_{kind}"
    s = t(key, lang=lang)
    return "" if s == key else s


def compute_suggestions(index: core.SheetIndex, trace: core.SheetTrace,
                        max_candidates: int = 3) -> dict[int, list[dict]]:
    """NG1ルールに対する「ニアミス候補」と保守的な修正案を計算する。

    - 候補: パターンのリテラル部分との部分一致/類似度で抽出
    - 提案: 元パターン | re.escape(候補セル値) の列挙(緩い .* 化はしない)
    - 影響: 提案パターンが同セクション内で新たに一致するセル一覧
    提案は表示のみで、自動適用は決してしない(決定論エンジンの信頼性を守る)。

    注意: 候補は文字列の部分一致・類似度で拾うため、無関係なセルを
    挙げることがある(適合率は高くない)。既定では無効で、
    --suggest / UIのチェックで明示的に有効化したときのみ計算する。
    """
    out: dict[int, list[dict]] = {}
    for i, rt in enumerate(trace.rule_traces):
        if rt.ng != "NG1":
            continue
        r0, r1 = trace.ranges[rt.section]
        literal = re.sub(r"[\\.^$*+?()\[\]{}|]", "", rt.rule.pattern)
        if len(literal) < 1:
            continue
        cands = []
        for r, c, v in index.iter_range(r0, r1):
            if rt.rule.regex.match(v):
                continue
            # 1文字だけのセル("φ" や "1" など)は、たまたま目印に含まれる
            # だけで高得点になり、無関係な候補として並んでしまう。目印が
            # 2文字以上あるときは候補にしない。
            if len(v.strip()) < 2 and len(literal) >= 2:
                continue
            contains = literal in v or v in literal
            ratio = difflib.SequenceMatcher(None, literal, v).ratio()
            score = 0.95 if contains else ratio
            if score >= 0.5:
                cands.append((score, r, c, v))
        cands.sort(key=lambda t: -t[0])
        items = []
        for score, r, c, v in cands[:max_candidates]:
            proposed = f"{rt.rule.pattern}|{re.escape(v)}"
            try:
                rx = re.compile(proposed)
            except re.error:
                continue
            impact = [(ir, ic, iv)
                      for ir, ic, iv in index.iter_range(r0, r1)
                      if rx.match(iv) and not rt.rule.regex.match(iv)]
            items.append({"row": r, "col": c, "value": v,
                          "score": int(score * 100),
                          "proposed": proposed,
                          "impact": impact[:5],
                          "impact_n": len(impact)})
        if items:
            out[i] = items
    return out


def compute_header_suggestions(index: core.SheetIndex,
                               trace: core.SheetTrace,
                               profile: core.Profile,
                               max_candidates: int = 3,
                               ) -> dict[int, list[dict]]:
    """見出しが取れなかったセクションの「ニアミス候補」を計算する。

    見出しが1つ外れると、そのセクションの項目が全て NG1 になる ―― 個々の
    ルールのニアミスより影響が大きいのに、原因(見出しの表記ゆれ)は
    ルール単位の提案からは見えない。見出しは「行の先頭セル」と照合される
    ので、各行の先頭セルから設定の見出しに似たものを探す。

    戻り値: セクション番号 -> 候補のリスト。各候補は
        row / col / value … 似ているセルの位置と文字列
        header            … 似ていた設定側の見出し
        score             … 類似度(%)
        proposed          … section_headers に足す1行(TOML)
    提案は表示のみで、自動適用はしない(compute_suggestions と同じ方針)。
    推定なので、無関係な行を挙げることがある。
    """
    out: dict[int, list[dict]] = {}
    known = profile.header_to_section
    for sec in range(1, len(trace.ranges)):
        r0, r1 = trace.ranges[sec]
        if r0 <= r1 and sec not in trace.rescued:
            continue                                # 見出しは取れている
        headers = [h for h, n in known.items() if n == sec]
        if not headers:
            continue
        cands = []
        for r in sorted(index.rows):
            cell = index.first_cell_of_row(r)
            if cell is None:
                continue
            c, v = cell
            text = v.strip()
            if len(text) < 2 or text in known:
                continue
            best, best_header = 0.0, ""
            for h in headers:
                contains = h in text or text in h
                score = (0.95 if contains else
                         difflib.SequenceMatcher(None, h, text).ratio())
                if score > best:
                    best, best_header = score, h
            if best >= 0.6:
                cands.append((best, r, c, text, best_header))
        cands.sort(key=lambda t: (-t[0], t[1]))
        items = [{"row": r, "col": c, "value": text, "header": header,
                  "score": int(score * 100),
                  "proposed": f"[{json.dumps(text, ensure_ascii=False)}, {sec}],"}
                 for score, r, c, text, header in cands[:max_candidates]]
        if items:
            out[sec] = items
    return out


def render_preview(index: core.SheetIndex, trace: core.SheetTrace,
                   profile: core.Profile,
                   suggestions: dict[int, list[dict]] | None = None,
                   lang: Optional[str] = None,
                   header_suggestions: dict[int, list[dict]] | None = None,
                   ) -> str:
    """SheetTrace からプレビューHTMLを生成する。

    lang: 画面文言(凡例・ステータス・ツールチップ等)の言語。省略時は
          chozu.i18n の現在の表示言語。セルの値そのものやルール名など
          プロファイル由来の文字列は対象外(翻訳しない)。

    サイドバーはOK/NG件数のサマリー付き、セクションは折りたたみ可能。
    """
    cell_cls: dict = {}
    cell_roles: dict = {}   # (r,c) -> ["3c", "3v", ...]

    def mark(rc, cls=None, role=None):
        if cls:
            cell_cls.setdefault(rc, set()).add(cls)
        if role:
            cell_roles.setdefault(rc, []).append(role)

    for cells in trace.unused.values():
        for r, c, _ in cells:
            mark((r, c), "u")
    for cells in trace.ignored.values():
        for r, c, _ in cells:
            mark((r, c), "e")

    suggestions = suggestions or {}
    header_suggestions = header_suggestions or {}
    # ニアミス候補セルに印(橙点線)。ルール連動ハイライトにも参加させる。
    for i, items in suggestions.items():
        for it in items:
            mark((it["row"], it["col"]), "nm", f"{i}n")
    for items in header_suggestions.values():
        for it in items:
            mark((it["row"], it["col"]), "nm")

    rule_meta = []
    for i, rt in enumerate(trace.rule_traces):
        rule_meta.append({"n": rt.rule.name, "p": rt.rule.pattern,
                          "m": _mode_label(rt.rule.mode, lang)})
        for (r, c, _v) in rt.matches:
            chosen = rt.chosen == (r, c)
            mark((r, c), "H" if chosen else "h", f"{i}{'C' if chosen else 'c'}")
        for (r, c) in rt.target_cells:
            if rt.ng == "NG2":
                mark((r, c), "x", f"{i}x")       # 必須の空振り(赤の斜線)
            elif rt.ng == "NG12":
                mark((r, c), "xo", f"{i}o")      # 任意の空振り(淡い斜線)
            elif rt.raw_value is not None:
                mark((r, c), "v", f"{i}v")

    # --- 値の申告(ValueNotice) ---
    # 同じセルに複数あっても三角は1つ。ツールチップには全部出す。
    cell_nk: dict = {}      # (r,c) -> ["ルール番号:種別", ...] (移動用)
    cell_nn: dict = {}      # (r,c) -> [ツールチップの行, ...]
    rule_nk: dict = {}      # ルール番号 -> {種別: 件数}
    empty = t("preview.notice_empty", lang=lang)
    for i, rt in enumerate(trace.rule_traces):
        for n in getattr(rt, "notices", ()):
            rc = (n.row, n.col)
            mark(rc, "nt")
            tok = f"{i}:{n.kind}"
            if tok not in cell_nk.setdefault(rc, []):
                cell_nk[rc].append(tok)
            line = (f"[{n.rule}] {n.kind}: {_notice_desc(n.kind, lang)}\n"
                    f"  {_visible(n.raw) if n.raw != '' else empty} → "
                    f"{_visible(n.output) if n.output != '' else empty}")
            if n.note:
                line += f"\n  {_visible(n.note)}"
            cell_nn.setdefault(rc, []).append(line)
            kinds = rule_nk.setdefault(i, {})
            kinds[n.kind] = kinds.get(n.kind, 0) + 1
    notice_total: dict = {}
    for kinds in rule_nk.values():
        for k, c in kinds.items():
            notice_total[k] = notice_total.get(k, 0) + c

    # サマリー計算(必須NGと任意NGを分ける)
    ng1_count = sum(1 for rt in trace.rule_traces if rt.ng == "NG1")
    ng2_count = sum(1 for rt in trace.rule_traces if rt.ng == "NG2")
    ng11_count = sum(1 for rt in trace.rule_traces if rt.ng == "NG11")
    ng12_count = sum(1 for rt in trace.rule_traces if rt.ng == "NG12")
    opt_ng = ng11_count + ng12_count
    ok_count = (len(trace.rule_traces)
                - ng1_count - ng2_count - ng11_count - ng12_count)

    sec_of_row: dict[int, int] = {}
    band_rows = set()
    for sec, (r0, r1) in enumerate(trace.ranges):
        if sec in trace.rescued:
            # 救済されたセクションは見出しが無く、範囲も隣のセクションと
            # 重なっている。行帯に入れると、隣の見出し行に救済側の色が
            # 付いてしまう(サイドバーではグレー表示なのに食い違う)。
            continue
        if r0 <= r1:
            band_rows.add(r0)
        for r in range(r0, r1 + 1):
            sec_of_row[r] = sec

    # --- グリッド ---
    ncols = index.last_col
    out = ["<table><thead><tr><th></th>"]
    for c in range(1, ncols + 1):
        col, cc = "", c
        while cc:
            cc, rem = divmod(cc - 1, 26)
            col = chr(65 + rem) + col
        out.append(f"<th>{col}</th>")
    out.append("</tr></thead><tbody>")

    for r in range(1, index.last_row + 1):
        band = ' class="bd"' if r in band_rows else ""
        style = ""
        if r in band_rows and (sec := sec_of_row.get(r)) is not None:
                                           
            style = f' style="background:{SECTION_COLORS[sec % len(SECTION_COLORS)]}"'
        out.append(f"<tr{band}><th{style}>{r}</th>")
        row_cells = dict(index.rows.get(r, ()))
        for c in range(1, ncols + 1):
            rc = (r, c)
            attrs = []
            if rc in cell_cls:
                attrs.append(f' class="{" ".join(sorted(cell_cls[rc]))}"')
            if rc in cell_roles:
                attrs.append(f' data-r="{" ".join(cell_roles[rc])}"')
            if rc in cell_nk:
                attrs.append(f' data-nk="{_esc(" ".join(cell_nk[rc]))}"'
                             f' data-nn="{_esc(chr(10).join(cell_nn[rc]))}"')
            norm = row_cells.get(c, "")
            raw = index.raw.get(rc)
            # 生値ツールチップ(data-o)は「正規化で見た目が変わった文字列セル」
            # にだけ付ける。数値セル(to_text(raw)==norm)や、正規化しても
            # 変化しないセル(norm==str(raw))には不要。前者を除くと生値と
            # 表示値が食い違うのは正規化された文字列だけになる。
            if raw is not None and core.to_text(raw) != norm and norm != str(raw):
                attrs.append(f' data-o="{_esc(raw)}"')
            out.append(f'<td{"".join(attrs)}>{_esc(norm)}</td>' if norm or attrs
                       else "<td></td>")
        out.append("</tr>")
    out.append("</tbody></table>")
    grid = "".join(out)

    # --- サイドバー ---
    side = [
        f'<h2>{_esc(trace.sheet)} — {t("preview.title_suffix", lang=lang)}</h2>',
        f'<div class="sum">OK: <span class="ok">{ok_count}</span>　'
        f'NG1: <span class="n1">{ng1_count}</span>　'
        f'NG2: <span class="n2">{ng2_count}</span>'
        + (f'　<span class="no">'
           f'{t("preview.optional_ng_summary", lang=lang, ng11=ng11_count, ng12=ng12_count)}'
           f'</span>' if opt_ng else '')
        + (f'　{t("preview.notice_label", lang=lang)}: '
           f'<span class="ntc">{sum(notice_total.values())}</span>'
           if notice_total else '')
        + '</div>'
        + (('<div>' + "".join(
            f'<span class="nk" title="{_esc(_notice_desc(k, lang))}" '
            f'onclick="nx(event,null,\'{k}\')">{k} ×{c}</span>'
            for k, c in sorted(notice_total.items(),
                               key=lambda kv: _notice_order(kv[0])))
            + '</div>') if notice_total else ''),
        (f'<div class="lg">'
         f'<span class="v">{t("preview.legend_value", lang=lang)}</span>'
         f'<span style="outline:2px solid #1d6fb8">{t("preview.legend_landmark", lang=lang)}</span>'
         f'<span class="x">{t("preview.legend_ng2", lang=lang)}</span>'
         f'<span class="xo">{t("preview.legend_ng12", lang=lang)}</span>'
         f'<span class="u">{t("preview.legend_unused", lang=lang)}</span>'
         f'<span class="e">{t("preview.legend_ignored", lang=lang)}</span>'
         f'<span class="nt">{t("preview.legend_notice", lang=lang)}</span>'
         f'</div>'),
        f'<p id="hint">{t("preview.hint", lang=lang)}</p>',
    ]

    # 使った設定の素性(パス・更新日時・内容ハッシュ)。
    # 「編集したはずの設定が反映されていない」事故に、開いた瞬間気づける。
    if getattr(profile, "stamp", None) is not None:
        side.append(f'<p class="stamp" title="{_esc(profile.stamp.name)}">'
                    f'{t("preview.config", lang=lang)}: '
                    f'{_esc(Path(profile.stamp.path).name)} '
                    f'({profile.stamp.mtime} / {profile.stamp.digest})</p>')

    # --- 条件(when)の判定結果 ---
    # 「設定は正しいのに必須にならない」理由をここで示す。引き金の採用値まで
    # 出すので、条件式が実データに合っていないのか、引き金自体が読めて
    # いないのかを切り分けられる。
    if trace.conditions:
        required_conds = {r.conditional for g in profile.rules for r in g
                          if r.conditional}
        side.append('<details open><summary style="background:#dde">'
                    f'<b>{t("preview.conditions", lang=lang)}</b></summary>')
        for c in trace.conditions:
            # 「→ 必須」と書けるのは、その条件をルールが直接参照している
            # ときだけ。部品として他の条件から使われているだけの条件に
            # 「成立 → 必須」と出すと、実際の挙動と食い違って見える。
            referenced = c.name in required_conds
            if c.trigger_missing:
                key = ("cond_trigger_missing" if referenced
                       else "cond_trigger_missing_part")
                badge = f'<span class="n1">{t("preview." + key, lang=lang)}</span>'
                val = t("preview.cond_no_value", lang=lang)
            elif c.holds:
                key = "cond_holds" if referenced else "cond_holds_part"
                badge = f'<span class="ok">{t("preview." + key, lang=lang)}</span>'
                val = _esc(c.trigger_value)
            else:
                key = "cond_fails" if referenced else "cond_fails_part"
                badge = f'<span class="no">{t("preview." + key, lang=lang)}</span>'
                val = _esc(c.trigger_value)
            if c.is_composite:
                # 合成条件は引き金が1つに定まらないので、構成と内訳を出す。
                # どの部品が原因で成立/不成立になったかを辿れるようにする。
                by_name = {o.name: o for o in trace.conditions}
                parts = []
                for ref in c.members:
                    sub = by_name.get(ref)
                    mark = "○" if (sub and sub.holds) else "×"
                    detail = ""
                    if sub is not None and not sub.is_composite:
                        detail = (f' <span class="p">{_esc(sub.rule)}</span>'
                                  f' = <span class="vt">'
                                  f'{_esc(sub.trigger_value) if sub.trigger_value is not None else t("preview.cond_no_value", lang=lang)}'
                                  f'</span>')
                    parts.append(f'<div class="sub">{mark} {_esc(ref)}'
                                 f'{detail}</div>')
                side.append(
                    f'<div class="r"><div><b>{_esc(c.name)}</b> {badge}</div>'
                    f'<div>{_esc(c.test)}</div>'
                    + "".join(parts) + '</div>')
            else:
                side.append(
                    f'<div class="r"><div><b>{_esc(c.name)}</b> {badge}</div>'
                    f'<div><span class="p">{_esc(c.rule)}</span> = '
                    f'<span class="vt">{val}</span></div>'
                    f'<div>{_esc(c.test)}</div></div>')
        side.append('</details>')

    for sec in range(len(trace.ranges)):
        rts = [(i, t) for i, t in enumerate(trace.rule_traces) if t.section == sec]
                                   
        if not rts:
            continue
        name = (profile.section_names[sec]
                if sec < len(profile.section_names) else str(sec))
        r0, r1 = trace.ranges[sec]
        # 救済されたセクション(scan_missing_sections)は範囲を持つが、
        # 見出しは見つかっていない。「取れている」ように見せない。
        detected = r0 <= r1 and sec not in trace.rescued
        # セクション色は「状態」ではなく、サイドバーと表の行帯を対応づける
        # ための識別色。見出しが取れなかったセクションは対応する行帯が表に
        # 無いので、識別色を使うと意味が無いうえ「正常そうな色」に見えて
        # しまう ―― その場合は中立のグレーにする。
        color = (SECTION_COLORS[sec % len(SECTION_COLORS)] if detected
                 else "#e6e6e6")
        rng = (t("preview.section_range", lang=lang, r0=r0, r1=r1)
               if detected else t("preview.section_no_header", lang=lang))

        # 状態は色に頼らず、件数バッジで明示する(色覚差にも配慮)。
        s_ng1 = sum(1 for _, rt in rts if rt.ng == "NG1")
        s_ng2 = sum(1 for _, rt in rts if rt.ng == "NG2")
        s_opt = sum(1 for _, rt in rts if rt.ng in ("NG11", "NG12"))
        s_ok = sum(1 for _, rt in rts if rt.ng is None)
        badges = f'<span class="ok">{s_ok}</span>'
        if s_ng1:
            badges += f' <span class="n1">NG1:{s_ng1}</span>'
        if s_ng2:
            badges += f' <span class="n2">NG2:{s_ng2}</span>'
        if s_opt:
            badges += (f' <span class="no">'
                       f'{t("preview.badge_optional", lang=lang)}:{s_opt}</span>')
        s_nt = sum(sum(rule_nk.get(i, {}).values()) for i, _ in rts)
        if s_nt:
            badges += (f' <span class="ntc">'
                       f'{t("preview.notice_label", lang=lang)}:{s_nt}</span>')

        has_ng = any(rt.ng in ("NG1", "NG2") for _, rt in rts)
        side.append(f'<details{" open" if has_ng else ""}>')
        side.append(f'<summary style="background:{color}">'
                    f'<b>{_esc(name)}</b> ({rng}) {badges}</summary>')
        # 見出しが取れていないセクションには、見出しのニアミス候補を出す。
        # ここを直せば、このセクションの NG1 がまとめて解消する。
        for it in header_suggestions.get(sec, []):
            side.append(
                f'<div style="margin:3px 0;padding:3px 5px;'
                f'background:#fff4e6;border:1px dotted #e07000;'
                f'border-radius:3px">'
                f'{t("preview.header_near_miss", lang=lang)}: '
                f'<span class="vt">{_esc(it["value"])}</span> '
                f'({t("preview.occurrence_label", lang=lang)}: '
                f'{it["row"]}行, {it["score"]}%)<br>'
                f'{t("preview.header_proposal", lang=lang)}: '
                f'<span class="p">{_esc(it["proposed"])}</span> '
                f'<button data-p="{_esc(it["proposed"])}" '
                f'onclick="event.stopPropagation();cpy(this)">'
                f'{t("preview.copy", lang=lang)}</button></div>')

        for i, rt in rts:
            st = (f'<span class="n1">{t("preview.ng1_label", lang=lang)}</span>'
                  if rt.ng == "NG1"
                  else f'<span class="n2">{t("preview.ng2_label", lang=lang)}</span>'
                  if rt.ng == "NG2"
                  else f'<span class="no">{t("preview.ng11_label", lang=lang)}</span>'
                  if rt.ng == "NG11"
                  else f'<span class="no">{t("preview.ng12_label", lang=lang)}</span>'
                  if rt.ng == "NG12"
                  else f'<span class="ok">{t("preview.ok", lang=lang)}</span>')
            note = ""
            vals = ""
            if rt.raw_value is not None:
                vl = t("preview.value_label", lang=lang)
                if rt.cleaned_value not in (None, rt.raw_value):
                    vals = (f'<div>{vl}: <span class="vt">{_esc(rt.raw_value)}'
                            f'</span> → <span class="vt">'
                            f'{_esc(rt.cleaned_value)}</span></div>')
                else:
                    vals = (f'<div>{vl}: <span class="vt">'
                            f'{_esc(rt.raw_value)}</span></div>')

            # 条件付き必須なら条件名を表示("この項目は kind=a の時のみ必須")
            cond_name = rt.rule.conditional
            cond_badge = (f' <span class="cond">'
                          f'{t("preview.conditional", lang=lang)}:'
                          f'{_esc(cond_name)}</span>' if cond_name else "")

            nk_html = ""
            if i in rule_nk:
                nk_html = "<div>" + "".join(
                    f'<span class="nk" title="{_esc(_notice_desc(k, lang))}'
                    f' — {_esc(t("preview.notice_next", lang=lang))}" '
                    f'onclick="nx(event,{i},\'{k}\')">{k} ×{c}</span>'
                    for k, c in sorted(rule_nk[i].items(),
                                       key=lambda kv: _notice_order(kv[0]))
                ) + "</div>"

            sug_html = ""
            for it in suggestions.get(i, []):
                imp = " / ".join(f"({r},{c}){_esc(v[:12])}"
                                 for r, c, v in it["impact"])
                impact_text = t("preview.impact_none", lang=lang,
                                n=it["impact_n"], detail=imp)
                sug_html += (
                    f'<div style="margin-top:3px;padding:3px 5px;'
                    f'background:#fff4e6;border:1px dotted #e07000;'
                    f'border-radius:3px">{t("preview.near_miss", lang=lang)}: '
                    f'<span class="vt">{_esc(it["value"])}</span> '
                    f'({t("preview.occurrence_label", lang=lang)}: {it["row"]}行, '
                    f'{it["score"]}%)<br>'
                    f'{t("preview.proposal", lang=lang)}: '
                    f'<span class="p">{_esc(it["proposed"])}</span> '
                    f'<button data-p="{_esc(it["proposed"])}" '
                    f'onclick="event.stopPropagation();cpy(this)">'
                    f'{t("preview.copy", lang=lang)}</button><br>'
                    f'{t("preview.impact", lang=lang)}: {impact_text}</div>')

            side.append(
                f'<div class="r" id="r{i}" onclick="sel({i})">'
                f'<div><b>{_esc(rt.rule.name)}</b> {st}{note}</div>'
                f'<div><span class="p">{_esc(rt.rule.pattern)}</span> '
                f'{_mode_label(rt.rule.mode, lang)} {_esc(rt.rule.offsets)} '
                f'occ:{rt.rule.occurrence}{cond_badge} '
                f'{t("preview.occurrence_label", lang=lang)}:{len(rt.matches)}'
                f'</div>{vals}{nk_html}{sug_html}</div>')

        side.append('</details>')

    role_map = {
        "c": t("preview.role_candidate", lang=lang),
        "C": t("preview.role_chosen", lang=lang),
        "v": t("preview.role_value", lang=lang),
        "x": t("preview.role_ng2_target", lang=lang),
        "o": t("preview.role_ng12_target", lang=lang),
        "n": t("preview.near_miss", lang=lang) + t("preview.proposal", lang=lang),
    }
    # <script> の中へ埋め込むJSON。項目名や目印に "</script>" が含まれると
    # そこでスクリプトが途切れて画面が壊れるので、"<" は \u003c にしておく
    # (JSONとしてもJavaScriptとしても同じ文字列になる)。
    dumps = lambda o: json.dumps(o, ensure_ascii=False,
                                 separators=(",", ":")).replace("<", "\\u003c")
    js = JS % (dumps(rule_meta), dumps(role_map),
              dumps(t("preview.raw_value_tooltip", lang=lang, v="")),
              dumps(t("preview.unused_tooltip", lang=lang)),
              dumps(t("preview.ignored_tooltip", lang=lang)),
              dumps(t("preview.copy", lang=lang)),
              dumps(t("preview.copied", lang=lang)),
              dumps(t("preview.notice_tooltip", lang=lang)))
    html_lang = lang or "ja"
    return (f"<!DOCTYPE html><html lang='{html_lang}'><head>"
            f"<meta charset='utf-8'>"
            f"<meta name='viewport' content='width=device-width,initial-scale=1'>"
            f"<title>chozu — {_esc(trace.sheet)}</title>"
            f"<style>{CSS}</style></head><body>"
            f"<div id='g'>{grid}</div><div id='s'>{''.join(side)}</div>"
            f"<script>{js}</script></body></html>")


def trace_sheet(reader: core.WorkbookReader, profile: core.Profile,
                sheet: str, clean_values=True,
                ) -> tuple[core.SheetIndex, core.SheetTrace]:
    index = reader.sheet_index(sheet)
    trace = core.SheetTrace()
    opt = core.ExtractOptions(clean_values=clean_values)
    core.extract_sheet(sheet, index, profile, opt, trace=trace)
    return index, trace


#: プレビュー出力対象の絞り込みモード。UIのコンボボックスと1対1で対応する。
SELECT_MODES = ("all", "ng", "unused", "ng_unused", "notices")


def _wanted(trace: core.SheetTrace, select) -> bool:
    """このシートのプレビューを出すか判定する。

    "ng" は必須NG(NG1/NG2)基準 ―― 任意NGのみのシートは含めない(従来どおり)。
    "unused" は取りこぼし候補(未使用セル)のあるシート。NGとは独立なので、
    「NGは無いが未使用セルは在る」シートを拾えるのがこのモードの狙い。
    "notices" は値の申告(ValueNotice)のあるシート。これも NG とは独立。
    """
    if select in (None, False, "all"):
        return True
    if select in (True, "ng"):          # True は旧 ng_only 互換
        return trace.has_ng
    if select == "unused":
        return trace.has_unused
    if select == "ng_unused":
        return trace.has_ng or trace.has_unused
    if select == "notices":
        return trace.has_notices
    return True


def _render_chunk(excel_path, profile_name, toml_path, sheets, out_dir, tag,
                  select, suggest=False, lang: Optional[str] = None,
                  on_sheet=None) -> "tuple[list[str], list[core.OutsideCells]]":
    """シートのまとまりを1プロセスで処理する。

    並列ワーカーの単位。ブックとプロファイルを **1度だけ** 開き、担当
    シートを順に処理する(シートごとに開き直さない)。これにより
    プロセス間で重複するのはブック1回分のパースだけになり、数千枚でも
    プロセス並列が割に合う。
    引数はすべてピクル可能な素の値(オブジェクトは各プロセスで再構築)。

    select: 出力対象の絞り込み。"all"(全部) / "ng"(必須NGあり) /
        "unused"(未使用セルあり) / "ng_unused"(どちらかがある) /
        "notices"(値の申告あり)。
    on_sheet: 1シート処理するたびに呼ぶ進捗コールバック(引数=シート名)。
        逐次実行のときだけ使う。並列時はプロセス境界を越えられないため
        渡さず、呼び出し側がチャンク完了単位で進捗を報告する。
    戻り値: (書き出したパスのリスト, 上限の外に値があったシートのリスト)。
        後者は絞り込みで HTML を出さなかったシートの分も含む。
    """
    profile = core.load_profile(toml_path, profile_name)
    reader = core.WorkbookReader(excel_path,
                                 need_formats=profile.uses_format_mode,
                                 normalizer=profile.normalizer,
                                 **profile.read_limits)
    mark = f"<meta charset='utf-8'>{_SOURCE_META}{_source_id(excel_path)}'>"
    out = []
    for sheet in sheets:
        if _stop is not None and _stop.is_set():
            break
        index, trace = trace_sheet(reader, profile, sheet)
        if on_sheet is not None:
            on_sheet(sheet)         # 処理済み(スキップ判定の前に数える)
        if not _wanted(trace, select):
            continue
        path = _preview_path(out_dir, tag, sheet)
        sug = compute_suggestions(index, trace) if suggest else None
        hsug = (compute_header_suggestions(index, trace, profile)
                if suggest else None)
        path.write_text(
            render_preview(index, trace, profile, suggestions=sug, lang=lang,
                           header_suggestions=hsug).replace(
                "<meta charset='utf-8'>", mark, 1),
            encoding="utf-8")
        out.append(str(path))
    return out, list(reader.outside.values())


_stop = None        # 並列ワーカーの中だけで使う、中止の旗


def _init_worker(stop) -> None:
    global _stop
    _stop = stop


_SOURCE_META = "<meta name='chozu-source' content='"


def _source_id(excel_path) -> str:
    """どのブックのプレビューかを見分ける印。

    パスそのものは書かない(HTML を人に渡すと、フォルダ名やユーザー名まで
    伝わってしまうため)。
    """
    path = os.path.normcase(os.path.abspath(excel_path))
    return hashlib.sha256(path.encode("utf-8", "replace")).hexdigest()[:12]


def _preview_path(out_dir, tag: str, sheet: str) -> Path:
    return (Path(out_dir)
            / f"preview_{tag}_{core.safe_filename(sheet)}.html")


def _free_tag(out_dir: Path, tag: str, excel_path, sheets) -> str:
    """別のブックのプレビューを上書きしないファイル名の付け方を決める。

    ふつうは tag のまま。同じシート名の、別のブックのプレビューが既にあれば、
    ブック名を足す。もう一度作るときは、自分の分だけを上書きする。
    印の無い古い HTML は、どのブックのものか分からないので上書きする。
    """
    mine = _source_id(excel_path)

    def taken(cand: str) -> bool:
        for sheet in sheets:
            try:
                with open(_preview_path(out_dir, cand, sheet), "r",
                          encoding="utf-8", errors="replace") as f:
                    head = f.read(400)
            except OSError:
                continue
            _, found, rest = head.partition(_SOURCE_META)
            if found and rest[:len(mine)] != mine:
                return True
        return False

    stem = core.safe_filename(Path(excel_path).stem)
    cand, n = tag, 1
    while taken(cand):
        cand = f"{tag}_{stem}" + (f"_{n}" if n > 1 else "")
        n += 1
    if cand != tag:
        logger.info(tr("別のブックのプレビューが {0} にあるので、ファイル名を "
                       "preview_{1}_... にします", out_dir, cand))
    return cand


def _render_chunk_star(args):
    return _render_chunk(*args)


def _cancelled(done: int, total: int) -> core.Cancelled:
    return core.Cancelled(tr("プレビューの作成を中止しました({done}/{total}シート処理済み)",
                             done=done, total=total))


def _chunks(seq, n):
    """seq を最大 n 個のほぼ均等なチャンクに分割する。"""
    n = max(1, min(n, len(seq)))
    size, extra = divmod(len(seq), n)
    out, i = [], 0
    for k in range(n):
        step = size + (1 if k < extra else 0)
        if step:
            out.append(seq[i:i + step])
            i += step
    return out


_SRC_ESC = {"\\": "\\\\", "\t": "\\t", "\n": "\\n", "\r": "\\r",
            "\u3000": "\\u3000", "|": "\\|"}


def source_value_text(value) -> str:
    """取得元セルの表に載せる値。**整えずに**見える形にする。

    人や AI が手で書き写すと、末尾のタブや全角空白を無意識に整えて
    しまう。ここでは値を変えず、見えない文字だけを \\t / \\u3000 のように
    書き表し、「」で囲んで前後の空白の有無も分かるようにする。
    Markdown の表を壊さないよう | も逃がす。
    """
    if value is None:
        return ""
    return "「" + "".join(_SRC_ESC.get(ch, ch) for ch in str(value)) + "」"


def sources_rows(recs: "list[dict]") -> "list[list[str]]":
    """トレース(collect_traces の結果)から、取得元セルの表の行を作る。

    1ルール1行。列はシート/項目/値/セル/目印/状態(目印は採用した
    見出しセルの番地)。値は extract が書く
    値そのもの(source_value_text で見える形にしたもの)。範囲のルールは
    セル列に参照したセルを並べる。
    """
    rows = []
    for rec in recs:
        for r in rec.get("rules", []):
            cells = ", ".join(c["a1"] for c in r.get("target_cells", []))
            # 目印は番地だけ。トレースの候補の文字は照合用に空白などを
            # 整えた形なので、値と並べると取り違えのもとになる。
            ch = r.get("chosen")
            mark = ch["a1"] if ch else ""
            state = [r["ng"]] if r.get("ng") else []
            state += sorted({n["kind"] for n in r.get("notices", [])})
            sheet = source_value_text(rec.get("sheet", ""))[1:-1]
            rows.append([sheet,
                         r["name"],
                         source_value_text(r.get("value")) if not r.get("ng")
                         else "",
                         cells, mark, ", ".join(state) or "OK"])
    return rows


def write_sources_table(path, recs: "list[dict]") -> Path:
    """取得元セルの表を Markdown で書く(UTF-8)。"""
    head = [tr("シート"), tr("項目"), tr("値"), tr("セル"), tr("目印"),
            tr("状態")]
    lines = ["| " + " | ".join(head) + " |",
             "|" + "---|" * len(head)]
    lines += ["| " + " | ".join(row) + " |" for row in sources_rows(recs)]
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def collect_traces(excel_path, profile_name, toml_path,
                   which="all", sheets: Optional[list] = None,
                   lang: Optional[str] = None,
                   suggest: bool = False) -> "list[dict]":
    """シートのトレースを機械可読な辞書のリストとして集める。

    プレビューHTMLと同じ SheetTrace から作るので、色や配置に符号化する
    前の素のデータが得られる ―― LLM/スクリプトはこちらを読む方が速く、
    「候補0件だからランドマークが当たっていない」といった診断を推測なしに
    行える。

    逐次で処理する: 出力が1本のファイルに集まるため並列化の利点が小さく、
    シート順も保ちたいため。

    suggest: True で、NG1 のルールと見出しが取れなかったセクションに
        ニアミス候補を付ける(HTMLの --suggest と同じ計算。推定)。
    """
    from chozu import trace_json

    profile = core.load_profile(toml_path, profile_name)
    reader = core.WorkbookReader(excel_path,
                                 need_formats=profile.uses_format_mode,
                                 normalizer=profile.normalizer,
                                 **profile.read_limits)
    skip = set(profile.skip_sheets)
    if sheets is not None:
        targets = [s for s in sheets if s not in skip]
        select = "all"
    elif isinstance(which, (list, tuple)):
        targets = [s for s in which if s not in skip]
        select = "all"
    else:
        if which not in SELECT_MODES:
            raise ValueError(
                tr(("which が不正です: {which!r} (指定できるのは "
                    "{v} かシート名のリスト)"),
                   which=which,
                   v=', '.join(SELECT_MODES)))
        targets = [s for s in reader.sheet_names if s not in skip]
        select = which

    src = Path(excel_path).name
    out = []
    for name in targets:
        index, trace = trace_sheet(reader, profile, name)
        if not _wanted(trace, select):
            continue
        sug = compute_suggestions(index, trace) if suggest else None
        hsug = (compute_header_suggestions(index, trace, profile)
                if suggest else None)
        out.append(trace_json.sheet_to_dict(
            trace, profile, source=src, suggestions=sug,
            header_suggestions=hsug))
    core.log_outside(reader.outside.values())
    return out


def build_previews(excel_path, profile_name, toml_path,
                   which="ng", out_dir="./out/preview",
                   tag: Optional[str] = None,
                   sheets: Optional[list] = None,
                   workers: Optional[int] = None,
                   suggest: bool = False,
                   lang: Optional[str] = None,
                   progress=None, should_cancel=None,
                   warn_outside: bool = True) -> list[Path]:
    """複数シートのプレビューHTMLを一括生成する。

    which:   出力対象の絞り込み。シート名のリストか、次のいずれか:
             "all"       … 全シート
             "ng"        … 必須NG(NG1/NG2)のあったシートのみ
             "unused"    … 未使用セル(取りこぼし候補)のあるシートのみ
             "ng_unused" … 必須NG または 未使用セルのあるシート
             "notices"   … 値の申告(ValueNotice)のあるシートのみ
    sheets:  対象シートを明示指定(抽出で得たシート一覧を渡せば、
             全シートを走査し直さずに済む。which より優先。この場合は
             既に絞り込み済みとみなし、追加のフィルタはかけない)。
    workers: 並列プロセス数。None なら自動(シート数と CPU から決定)、
             1 なら逐次。
    suggest: NG1に対するニアミス提案を含めるか(既定 False)。
             提案は文字列類似度による推定で適合率が高くないため、
             既定では出さない。設定を作り込む場面でのみ有効化する。
    lang:    プレビュー画面文言の言語。省略時は chozu.i18n の現在の表示言語。
    progress: 進捗コールバック progress(done, total, name)。処理済みシート数
             done、総数 total、直近シート名 name を受け取る。逐次実行では
             1シートごと、並列実行ではチャンク完了ごとに呼ばれる。UIの
             プログレスバー用(抽出時の progress と同じ形)。
    should_cancel: 中止を問い合わせる関数。True を返すと core.Cancelled を
             送出する。処理中のシートは書き終えてから止まるので、書きかけの
             HTML は残らない(それまでに作った分は残る)。
    warn_outside: max_row / max_col の外に値があることをログで知らせるか。
             直前の抽出で知らせてあるとき(GUI)だけ False にする。
    戻り値:  生成したHTMLのパス一覧
    """
    profile = core.load_profile(toml_path, profile_name)
    skip = profile.skip_sheets

    # 対象シートの決定。sheets 明示指定が最優先。この場合ブックを
    # 開いてシート名を列挙する必要すらない(抽出側が既に把握済み)。
    if sheets is not None:
        targets = [s for s in sheets if s not in skip]
        select = "all"            # 既に絞り込み済みとみなす
    elif isinstance(which, (list, tuple)):
        targets = [s for s in which if s not in skip]
        select = "all"
    else:
        # モード指定: シート名の列挙にだけブックを開く。実際の判定は
        # 各シートのトレースを見る _wanted() が行う。
        if which not in SELECT_MODES:
            raise ValueError(
                tr(("which が不正です: {which!r} (指定できるのは "
                    "{v} かシート名のリスト)"),
                   which=which,
                   v=', '.join(SELECT_MODES)))
        reader = core.WorkbookReader(
            excel_path, need_formats=profile.uses_format_mode,
            **profile.read_limits)
        targets = [s for s in reader.sheet_names if s not in skip]
        select = which

    out_dir = core.make_out_dir(out_dir)
    tag = _free_tag(out_dir, tag or profile_name, excel_path, targets)

    # 並列数の自動決定。シートが少なければ逐次(プロセス起動コスト回避)。
    # 目安として1プロセスあたり最低16枚は担当させる。
    if workers is None:
        cpu = os.cpu_count() or 1
        workers = max(1, min(cpu, len(targets) // 16)) if targets else 1

    out_s, tag_s = str(out_dir), tag
    written: list[Path] = []
    outside: list[core.OutsideCells] = []
    total = len(targets)

    if workers <= 1 or len(targets) < 32:
        # 逐次: ブックは1度だけ開いて全対象シートを処理。進捗は1シート単位。
        done = 0

        def _on_sheet(sheet):
            nonlocal done
            if should_cancel is not None and should_cancel():
                raise _cancelled(done, total)
            done += 1
            if progress is not None:
                progress(done, total, sheet)

        paths, outside = _render_chunk(
            str(excel_path), profile_name, str(toml_path), targets, out_s,
            tag_s, select, suggest, lang, on_sheet=_on_sheet)
        written.extend(Path(p) for p in paths)
    else:
        # シートをチャンクに分け、各プロセスがブックを1度開いて担当分を処理。
        # プロセス間で重複するのはブックのパース(workers回)だけ。
        # 進捗はプロセス境界を越えられないため、チャンク完了単位で報告する
        # (ex.map は投入順に結果を返すので chunks と zip できる)。
        chunks = _chunks(targets, workers)
        args = [(str(excel_path), profile_name, str(toml_path), ch,
                 out_s, tag_s, select, suggest, lang) for ch in chunks]
        done = 0
        # チャンクは大きいので、終わりを待つと中止が何十秒も効かない。
        # プロセス間で共有する旗を立て、各プロセスが1シートごとに見る。
        stop = multiprocessing.Event()
        with ProcessPoolExecutor(max_workers=workers, initializer=_init_worker,
                                 initargs=(stop,)) as ex:
            futures = [ex.submit(_render_chunk_star, a) for a in args]
            for ch, fut in zip(chunks, futures):
                while not wait([fut], timeout=0.1).done:
                    if should_cancel is not None and should_cancel():
                        stop.set()
                paths, found = fut.result()
                written.extend(Path(p) for p in paths)
                outside.extend(found)
                if stop.is_set():
                    continue
                done += len(ch)
                if progress is not None:
                    progress(done, total, ch[-1] if ch else "")
        if stop.is_set():
            raise _cancelled(done, total)

    if warn_outside:
        core.log_outside(outside)
    logger.info(tr("プレビュー生成: {0}件 → {1} (workers={2})", len(written), out_dir, workers))
    return written


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=tr("chozu 抽出プレビュー"))
    ap.add_argument("excel")
    ap.add_argument("profile")
    ap.add_argument("--toml", default=core.DEFAULT_TOML,
                    help=tr("設定TOMLファイル(既定: {DEFAULT_TOML})",
                            DEFAULT_TOML=core.DEFAULT_TOML))
    ap.add_argument("--sheet", default=None, help=tr("対象シート(省略時は先頭)"))
    ap.add_argument("--all", action="store_true", help=tr("全シートを一括生成"))
    ap.add_argument("--ng", action="store_true", help=tr("NGシートのみ一括生成"))
    ap.add_argument("--unused", action="store_true",
                    help=tr("未使用セル(取りこぼし候補)のあるシートのみ一括生成"))
    ap.add_argument("--ng-unused", action="store_true",
                    help=tr("NG または 未使用セルのあるシートを一括生成"))
    ap.add_argument("--notices", action="store_true",
                    help=tr("値の申告(日付変換など)のあるシートのみ一括生成"))
    # 既定値は使う場所で補う(None のままなら「指定されなかった」と分かる)
    ap.add_argument("-o", "--out", default=None,
                    help=tr(("単一シート時の出力ファイル(既定: preview.html)"
                             "。--format json/jsonl ではトレースの出力ファイル")))
    ap.add_argument("--out-dir", default=None,
                    help=tr(("一括生成時の出力ディレクトリ(既定: ./out/preview)"
                             "。--format json/jsonl では、-o を省略したときに "
                             "trace.json(l) を置くディレクトリ")))
    ap.add_argument("--workers", type=int, default=None,
                    help=tr("並列プロセス数(既定: 自動 / 1で逐次)"))
    ap.add_argument("--suggest", action="store_true",
                    help=tr(("NG1のニアミス提案と、取れなかったセクション見出しのニアミス提案を表示(推定のため誤検出あり)"
                             "。--format json/jsonl ではトレースに含める")))
    ap.add_argument("--lang", default=None,
                    help=tr("メッセージとプレビュー画面の言語(ja/en)。"
                         "省略時、メッセージは環境変数 CHOZU_LANG か OS の言語、"
                         "プレビュー画面は CHOZU_LANG か ja"))
    ap.add_argument("--format", choices=("html", "json", "jsonl", "sources"),
                    default="html",
                    help=tr(("出力形式(既定: html)。json/jsonl は色や配置に符号化しない素のトレースで、"
                             "機械処理向け。sources は取得元セルの表(Markdown)")))
    ap.add_argument("--indent", action="store_true",
                    help=tr("--format json のとき整形して出力する(人が読む用)"))
    args = ap.parse_args(argv)
    from chozu.i18n import output_language
    out_lang = output_language(args.lang)
    logging.basicConfig(level=logging.INFO, format="%(message)s")

    if args.format in ("json", "jsonl", "sources"):
        from chozu import trace_json
        which = ("all" if args.all else
                 "ng_unused" if args.ng_unused else
                 "unused" if args.unused else
                 "notices" if args.notices else
                 "ng" if args.ng else "all")
        sheets = [args.sheet] if args.sheet else None
        if args.out is not None:
            core.guard_output(args.out, args.excel, args.toml)
        recs = collect_traces(args.excel, args.profile, args.toml,
                              which=which, sheets=sheets, lang=out_lang,
                              suggest=args.suggest)
        # 出力先: -o が最優先。無ければ --out-dir の中、どちらも無ければ
        # カレント。以前は --out-dir を指定しても無視してカレントに書いていた。
        out = args.out
        if out is None:
            name = ("sources.md" if args.format == "sources"
                    else f"trace.{args.format}")
            out = Path(args.out_dir or ".") / name
        if args.format == "sources":
            write_sources_table(out, recs)
            logger.info(tr("取得元セルの表: {0} ({1}シート)", out, len(recs)))
            return 0
        trace_json.write_traces(out, recs, jsonl=(args.format == "jsonl"),
                                indent=args.indent)
        logger.info(tr("トレース出力: {0} ({1}シート)", out, len(recs)))
        return 0

    if args.all or args.ng or args.unused or args.ng_unused or args.notices:
        which = ("all" if args.all else
                 "ng_unused" if args.ng_unused else
                 "unused" if args.unused else
                 "notices" if args.notices else "ng")
        build_previews(args.excel, args.profile, args.toml,
                       which=which,
                       out_dir=args.out_dir or "./out/preview",
                       workers=args.workers,
                       suggest=args.suggest, lang=out_lang)
        return 0

    profile = core.load_profile(args.toml, args.profile)
    reader = core.WorkbookReader(args.excel,
                                 need_formats=profile.uses_format_mode,
                                 normalizer=profile.normalizer,
                                 **profile.read_limits)
    candidates = [s for s in reader.sheet_names
                  if s not in profile.skip_sheets]
    if not args.sheet and not candidates:
        raise core.SheetError(
            tr(("{name}: 対象のシートがありません(全てのシートが skip_sheets "
                "に入っています)"),
               name=Path(args.excel).name))
    sheet = args.sheet or candidates[0]
    out_html = core.guard_output(args.out or "preview.html",
                                 args.excel, args.toml)
    index, trace = trace_sheet(reader, profile, sheet)
    core.log_outside(reader.outside.values())
    sug = compute_suggestions(index, trace) if args.suggest else None
    hsug = (compute_header_suggestions(index, trace, profile)
            if args.suggest else None)
    out_html.write_text(
        render_preview(index, trace, profile, suggestions=sug,
                       lang=out_lang, header_suggestions=hsug),
        encoding="utf-8")
    logger.info(tr("プレビュー生成: {0} (シート: {1})", out_html, sheet))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
