# -*- coding: utf-8 -*-
"""現場の帳票に近い、架空の製造仕様書サンプル(realistic_sample.xlsx)を作る。

    python examples/make_realistic_sample.py [シード値]

社名・品番・数値はすべて架空。実在の帳票は一切使っていない。
シード値(省略時 20261207)が同じなら、毎回同じファイルができる。値を変えると
別の「ばらつき方」のファイルができるので、設定の頑健さを試すのに使える。

わざと入れてある「現場あるある」:
  - 見出し行の上の空行数がシートごと・見出しごとにばらばら(0〜3行)
  - 全角・半角の混在(文字単位でランダム)。ラベルも値も
  - ラベル内の空白(半角・全角・タブ)、値の前後の空白
  - 結合セル(表題・ラベル・値)に加え、意味のない場所の結合(空の帯、空の四角)
  - ゴミ: 記号だけのセル、空白だけのセル、「※」「○」付きの値、メモ書き、
    右側の余白列に散らばった謎の文字や数字
  - ラベルの表記ゆれ(幅/巾、全長/全 長)
  - 値の書式ゆれ(単位付き、括弧付き品番、「図番:」付き)
  - 空欄(任意項目の備考、1枚だけ必須項目の記入漏れ)
  - 行数が変わる部品明細(2〜5行)
  - 品種によって必要な欄が変わる(特殊品だけ追加試験がある)
"""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from pathlib import Path
import datetime as dt
import random
import sys

thin = Side(style="thin")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

HALF_SP = " "
FULL_SP = "　"
SPACES = [HALF_SP, HALF_SP, FULL_SP, "\t"]

GARBAGE = ["-", "－", "／", "/", "○", "×", "※", "※1", "###", "0", "0.0", "?", "？", "ｰ",
           "・・・", "---", "N/A", "未", "済", "ﾁｪｯｸ", "ok", "ＯＫ", "(  )", "〃", "→", "★",
           "12", "3.5", "　", " ", "  ", "メモ", "要確認", "再", "kg"]
BANNERS = ["", "", "", " ", "　", "－ － －", "※", "～"]


# ---- 文字のゆらぎ -------------------------------------------------------

def to_full(ch):
    if ch == " ":
        return FULL_SP
    if "!" <= ch <= "~":
        return chr(ord(ch) + 0xFEE0)
    return ch


def to_half(ch):
    if ch == FULL_SP:
        return " "
    if "！" <= ch <= "～":
        return chr(ord(ch) - 0xFEE0)
    return ch


def mixw(s, rng, p_full=0.5):
    """文字ごとに全角/半角をランダムに切り替える(切り替えられる文字だけ)。"""
    if not isinstance(s, str):
        return s
    return "".join(to_full(c) if rng.random() < p_full else to_half(c) for c in s)


def sprinkle(s, rng, p=0.35):
    """文字の間に空白(半角・全角・タブ)をばらまく。ラベル用。"""
    if not isinstance(s, str):
        return s
    out = []
    for i, c in enumerate(s):
        out.append(c)
        if i < len(s) - 1 and rng.random() < p:
            out.append(rng.choice(SPACES))
    return "".join(out)


def pad(s, rng, p=0.35):
    """値の前後に空白を付ける(中は触らない)。"""
    if not isinstance(s, str):
        return s
    pre = rng.choice(SPACES) * rng.randint(1, 2) if rng.random() < p else ""
    post = rng.choice(SPACES) * rng.randint(1, 2) if rng.random() < p else ""
    return pre + s + post


def label(s, rng):
    return mixw(sprinkle(s, rng), rng)


def value(s, rng):
    return pad(mixw(s, rng), rng)


# ---- シートの中身 -------------------------------------------------------

SHEETS = [
    # 数字・日付は「文字列」「数値」のどちらもありうる
    dict(name="仕様_A101", issue="発行日", date=dt.datetime(2026, 4, 1), part="DM-A101",
         kind="標準", wl="幅", w=8.5, ll="全長", l=120,
         bom=[("P-01", "ガラス管", 1), ("P-02", "端子", 2)],
         time=30, extra=None, note=None, memo=None),
    dict(name="仕様_A102", issue="発 行", date="2026/4/3", part="(DM-A102)",
         kind="標準", wl="巾", w="9.0", ll="全 長", l="150mm",
         bom=[("P-01", "ガラス管", 1), ("P-02", "端子", 2), ("P-07", "絶縁スリーブ", 2)],
         time="30", extra=None, note="客先承認済み", memo="※旧版から寸法変更あり"),
    dict(name="仕様_B201", issue="発行日", date=dt.datetime(2026, 4, 10), part="図番:DM-B201",
         kind="特殊", wl="幅", w=10, ll="全 長", l=200,
         bom=[("P-01", "ガラス管", 1), ("P-03", "端子(大)", 2), ("P-07", "絶縁スリーブ", 2),
              ("P-09", "リード線", 2), ("P-11", "固定金具", 1)],
         time=60, extra="耐振動 2h", note=None, memo=None),
    # 記入漏れの例: 幅が空、特殊品なのに追加試験も空 → NG2 が出る
    dict(name="仕様_B202", issue="発行日", date=dt.datetime(2026, 4, 12), part="DM-B202",
         kind="特殊", wl="幅", w=None, ll="全長", l=180,
         bom=[("P-01", "ガラス管", 1), ("P-03", "端子(大)", 2)],
         time=60, extra=None, note=None, memo="寸法未確定"),
]

BOM_ROWS = 5          # 部品明細の枠は常に5行(印刷済みの枠。埋まっていない行は空欄)
MAX_COL = 11          # ゴミを撒く右端(K列)


class Sheet:
    def __init__(self, ws, rng):
        self.ws, self.rng = ws, rng
        self.used = set()       # 意味のあるセル(ゴミで上書きしない)

    def put(self, ref, v, merge=None, bold=False, box=True):
        ws = self.ws
        ws[ref] = v
        if bold:
            ws[ref].font = Font(bold=True)
        ws[ref].alignment = Alignment(vertical="center")
        cells = ws[merge] if merge else ((ws[ref],),)
        if merge:
            ws.merge_cells(merge)
        for row in cells:
            for c in row:
                self.used.add(c.coordinate)
                if box:
                    c.border = BOX

    def gap(self, r, lo=0, hi=3):
        """見出しの上に 0〜3 行の隙間を空ける。隙間にもゴミを置くことがある。"""
        n = self.rng.randint(lo, hi)
        for k in range(n):
            row = r + k
            roll = self.rng.random()
            if roll < 0.25:       # 空の結合帯
                self.ws.merge_cells(f"A{row}:F{row}")
                self.ws[f"A{row}"] = self.rng.choice(BANNERS) or None
                self.used.update(f"{c}{row}" for c in "ABCDEF")
            elif roll < 0.5:      # ぽつんとゴミ
                col = self.rng.choice("ABCDEF")
                self.ws[f"{col}{row}"] = self.rng.choice(GARBAGE)
                self.used.add(f"{col}{row}")
        return r + n


def build(ws, s, rng):
    sh = Sheet(ws, rng)
    lab, val = (lambda t: label(t, rng)), (lambda t: value(t, rng))
    num = lambda x: val(x) if isinstance(x, str) else x   # 数値はそのまま

    r = sh.gap(1)                                          # 表題の上の隙間(0〜3行)
    sh.put(f"A{r}", lab("製 造 仕 様 書"), f"A{r}:F{r}", bold=True)
    ws[f"A{r}"].alignment = Alignment(horizontal="center")

    r += 1
    sh.put(f"A{r}", lab(s["issue"]), f"A{r}:B{r}"); sh.put(f"C{r}", num(s["date"]), f"C{r}:D{r}")
    r += 1
    sh.put(f"A{r}", lab("品　番"), f"A{r}:B{r}");   sh.put(f"C{r}", val(s["part"]), f"C{r}:D{r}")
    sh.put(f"E{r}", lab("品種"));                   sh.put(f"F{r}", val(s["kind"]))

    r = sh.gap(r + 1)                                      # 見出し1の上
    sh.put(f"A{r}", lab("1.寸法"), bold=True, box=False)
    r += 1
    sh.put(f"A{r}", lab(s["wl"]), f"A{r}:B{r}");    sh.put(f"C{r}", num(s["w"]))
    r += 1
    sh.put(f"A{r}", lab(s["ll"]), f"A{r}:B{r}");    sh.put(f"C{r}", num(s["l"]))

    r = sh.gap(r + 1)                                      # 見出し2の上
    sh.put(f"A{r}", lab("2.部品明細"), bold=True, box=False)
    r += 1
    sh.put(f"A{r}", lab("部品番号")); sh.put(f"B{r}", lab("名称"), f"B{r}:D{r}"); sh.put(f"E{r}", lab("数量"))
    for i in range(BOM_ROWS):
        rr = r + 1 + i
        if i < len(s["bom"]):
            no, nm, q = s["bom"][i]
            sh.put(f"A{rr}", val(no)); sh.put(f"B{rr}", val(nm), f"B{rr}:D{rr}"); sh.put(f"E{rr}", q)
        else:                                  # 枠だけ。ときどき空白だけが入っている
            sh.put(f"A{rr}", rng.choice([None, None, " ", FULL_SP]))
            sh.put(f"B{rr}", None, f"B{rr}:D{rr}"); sh.put(f"E{rr}", None)
    r += BOM_ROWS

    r = sh.gap(r + 1)                                      # 見出し3の上
    sh.put(f"A{r}", lab("3.検査"), bold=True, box=False)
    r += 1
    sh.put(f"A{r}", lab("試験時間(分)"), f"A{r}:B{r}"); sh.put(f"C{r}", num(s["time"]))
    if s["kind"] == "特殊":
        r += 1
        sh.put(f"A{r}", lab("追加試験"), f"A{r}:B{r}"); sh.put(f"C{r}", val(s["extra"]), f"C{r}:F{r}")
    r += 2
    sh.put(f"A{r}", lab("備 考"), f"A{r}:B{r}");       sh.put(f"C{r}", val(s["note"]), f"C{r}:F{r}")
    last = r
    if s["memo"]:
        ws[f"H{rng.randint(2, last)}"] = val(s["memo"])

    scatter_garbage(sh, last)
    for col, w in zip("ABCDEFGHIJK", (10, 6, 10, 10, 8, 10, 3, 18, 8, 8, 8)):
        ws.column_dimensions[col].width = w


def scatter_garbage(sh, last):
    """意味のない場所にゴミを撒く。意味のあるセルは壊さない。"""
    ws, rng = sh.ws, sh.rng
    # 1) 値の右隣・余白列(G〜K)にぽつぽつ
    for _ in range(rng.randint(4, 9)):
        ref = f"{rng.choice('DEFGHIJK')}{rng.randint(1, last + 3)}"
        if ref not in sh.used:
            ws[ref] = rng.choice(GARBAGE)
            sh.used.add(ref)
    # 2) 意味のない結合: 余白列に空の四角
    for _ in range(rng.randint(1, 3)):
        c0 = rng.choice("HIJ")
        r0 = rng.randint(1, max(1, last - 1))
        h, w = rng.randint(1, 3), rng.randint(2, 3)
        c1 = chr(min(ord(c0) + w - 1, ord("K")))
        rect = [f"{chr(c)}{r}" for r in range(r0, r0 + h) for c in range(ord(c0), ord(c1) + 1)]
        if any(x in sh.used for x in rect):
            continue
        ws.merge_cells(f"{c0}{r0}:{c1}{r0 + h - 1}")
        ws[f"{c0}{r0}"] = rng.choice([None, None, "　", "－", "※"])
        sh.used.update(rect)
    # 3) 表の外側(最終行より下)にもゴミ
    for _ in range(rng.randint(0, 3)):
        ref = f"{rng.choice('ABCDEFGH')}{last + rng.randint(2, 5)}"
        ws[ref] = rng.choice(GARBAGE)


def main():
    seed = int(sys.argv[1]) if len(sys.argv) > 1 else 20261207
    wb = Workbook()
    wb.remove(wb.active)
    for i, s in enumerate(SHEETS):
        build(wb.create_sheet(s["name"]), s, random.Random(seed * 100 + i))
    out = Path(__file__).with_name("realistic_sample.xlsx")
    wb.save(out)
    print(f"wrote {out} (seed={seed})")


if __name__ == "__main__":
    main()
