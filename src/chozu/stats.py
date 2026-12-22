# -*- coding: utf-8 -*-
"""chozu — 実行全体の分析用集計(ルール別・余りセル・シート類型)

## なぜ独立モジュールなのか

分析指標は今後も足したくなる部分なので、集計を1つの **合算可能な入れ物**
(RunStats)に閉じ込めてある。指標を増やすときは

  1. RuleStat / RunStats にフィールドを足す
  2. merge() に合算の1行を足す

の2箇所だけで済み、extract_sheet などの呼び出し規約(引数・戻り値の個数)を
触らずに済む。以前 SheetStat に項目を足すたびにタプルの要素数が変わって
呼び出し側まで波及したので、その繰り返しを避ける形にした。

## 速度について

- **候補数の集計は追加コストがほぼ無い。** extract_sheet は境界行の判定用に
  既に「全セル × 全ルール」で正規表現を回しており、その場で整数を1つ
  増やすだけで候補数が取れる。走査は増えない。
- 採用値・余りセルの集計は辞書への加算のみ。ただし放置すると
  シート数 × 種類数でメモリが伸びるので、種類数に上限(MAX_*)を設けて
  打ち切る。打ち切ったかどうかは truncated フラグで分かる。
- 不要なら ExtractOptions(collect_stats=False) で丸ごと止められる。

## 並列実行

ワーカーごとに RunStats を作り、親プロセスで merge() する。中身は
dict / Counter / int のみでピクル可能(ラムダやコンパイル済み正規表現は
持たない)。
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from typing import Optional

#: ルールごとに覚える「採用値の種類」の上限。超えたら新しい値は数えない。
MAX_VALUES_PER_RULE = 200
#: 覚える「余りセルの位置」の上限。
MAX_UNUSED_SPOTS = 500
#: 位置ごとに覚える値の例の数。
MAX_SPOT_SAMPLES = 3
#: 例示用に覚えるシート名の数(ルール別・類型別それぞれ)。
MAX_SHEET_SAMPLES = 10
#: 覚えるシート類型の上限。
MAX_SIGNATURES = 200


def _sample(lst: list, value, cap: int) -> None:
    if len(lst) < cap and value not in lst:
        lst.append(value)


@dataclass(slots=True)
class RuleStat:
    """1ルールの、実行全体での成績。

    「当たったか(hit)」と「値が取れたか(filled)」は別に数える ―― ランド
    マークは当たっているのに値が空(NG2/NG12)なのか、そもそもランドマークが
    当たっていない(NG1/NG11)のかで、直す場所が全く違うため。
    """

    section: int
    section_name: str
    name: str
    pattern: str
    sheets: int = 0             # 評価されたシート数
    hits: int = 0               # ランドマークが1つ以上当たったシート数
    filled: int = 0             # 値が取れたシート数
    cand_zero: int = 0          # 候補0のシート数
    cand_one: int = 0           # 候補1のシート数
    cand_many: int = 0          # 候補2つ以上のシート数(取り違えの温床)
    cand_max: int = 0           # 1シートあたりの最大候補数
    values: Counter = field(default_factory=Counter)
    values_truncated: bool = False
    ordinal: int = 1            # name・目印が同じルールのうち何番目か
    multi_sheets: list = field(default_factory=list)   # 候補が複数だった例
    missing_sheets: list = field(default_factory=list)  # 当たらなかった例

    def observe(self, sheet: str, candidates: int, hit: bool,
                value: "Optional[str]") -> None:
        """1シート分の観測を加える(抽出ループから毎ルール呼ばれるホットパス)。

        呼び出し側が集計先オブジェクトを事前に解決しておく前提なので、
        ここでは辞書引きやキーのタプル生成をしない。
        """
        self.sheets += 1
        if candidates == 0:
            self.cand_zero += 1
        elif candidates == 1:
            self.cand_one += 1
        else:
            self.cand_many += 1
            if len(self.multi_sheets) < MAX_SHEET_SAMPLES:
                if sheet not in self.multi_sheets:
                    self.multi_sheets.append(sheet)
        if candidates > self.cand_max:
            self.cand_max = candidates
        if hit:
            self.hits += 1
        elif len(self.missing_sheets) < MAX_SHEET_SAMPLES:
            if sheet not in self.missing_sheets:
                self.missing_sheets.append(sheet)
        if value is not None:
            self.filled += 1
            values = self.values
            if value in values or len(values) < MAX_VALUES_PER_RULE:
                values[value] += 1
            else:
                self.values_truncated = True

    # --- 派生指標(表示側はこれを使う) ---
    @property
    def display_name(self) -> str:
        """表示用の名前。同名・同じ目印の2つ目以降は "name #2" と区別する。"""
        return self.name if self.ordinal <= 1 else f"{self.name} #{self.ordinal}"

    def hit_rate(self) -> float:
        return self.hits / self.sheets if self.sheets else 0.0

    def fill_rate(self) -> float:
        return self.filled / self.sheets if self.sheets else 0.0

    def is_dead(self) -> bool:
        """全シートで一度も当たっていない ―― 書き間違い/表記ゆれの疑い。

        「一部の様式で欠ける」のと違い、これはルールが機能していない状態。
        NG件数のグラフでは埋もれるので、独立して拾えるようにしてある。
        """
        return self.sheets > 0 and self.hits == 0

    def is_ambiguous(self) -> bool:
        """候補が複数あるシートがある ―― occ で先頭を黙って採用している。"""
        return self.cand_many > 0

    def distinct_values(self) -> int:
        return len(self.values)

    def is_constant(self) -> bool:
        """常に同じ値 ―― 隣の固定ラベルを拾っている疑い(2シート以上で判定)。"""
        return self.filled >= 2 and len(self.values) == 1

    def top_values(self, n: int = 5) -> list:
        return self.values.most_common(n)

    def merge(self, other: "RuleStat") -> None:
        self.sheets += other.sheets
        self.hits += other.hits
        self.filled += other.filled
        self.cand_zero += other.cand_zero
        self.cand_one += other.cand_one
        self.cand_many += other.cand_many
        self.cand_max = max(self.cand_max, other.cand_max)
        for v, n in other.values.items():
            if v in self.values or len(self.values) < MAX_VALUES_PER_RULE:
                self.values[v] += n
            else:
                self.values_truncated = True
        self.values_truncated = self.values_truncated or other.values_truncated
        for s in other.multi_sheets:
            _sample(self.multi_sheets, s, MAX_SHEET_SAMPLES)
        for s in other.missing_sheets:
            _sample(self.missing_sheets, s, MAX_SHEET_SAMPLES)


@dataclass(slots=True)
class UnusedSpot:
    """同じ位置で繰り返し取りこぼされているセル。

    余りセルを「値」で集計すると、備考本文のようにシートごとに中身が違う
    ものは1件ずつに散ってしまい埋もれる。位置で束ねると「毎回ここが
    抜けている」という系統的な穴として見える。
    """

    row: int
    col: int
    count: int = 0
    samples: list = field(default_factory=list)   # 値の例
    label_hint: str = ""      # 同じ行で左隣にあったラベルらしき値

    @property
    def a1(self) -> str:
        """A1形式の座標('C44')。

        chozu の内部座標は Excel と同じ1始まりなので、そのまま変換する。
        """
        col, name = self.col, ""
        while col:
            col, rem = divmod(col - 1, 26)
            name = chr(65 + rem) + name
        return f"{name}{self.row}"


@dataclass
class RunStats:
    """実行1回分の分析用集計。ワーカーごとに作って merge() で合算する。"""

    sheets: int = 0
    rules: dict = field(default_factory=dict)      # (sec, name, pattern)->RuleStat
    unused_spots: dict = field(default_factory=dict)   # (r,c)->UnusedSpot
    unused_truncated: bool = False
    signatures: Counter = field(default_factory=Counter)   # 類型->シート数
    signature_samples: dict = field(default_factory=dict)  # 類型->シート名
    signatures_truncated: bool = False
    # 帳票の種類(GUI ではプロファイル名)。違う種類を merge() したとき、欠落の
    # 類型は other_groups に分けて持つ。混ぜて多数派を決めると、様式が違う
    # だけの普通のシートが「外れシート」になるため。
    group: str = ""
    other_groups: dict = field(default_factory=dict)   # group -> RunStats

    # ------------------------------------------------------------ 収集
    def slots_for(self, profile) -> "list[list[RuleStat]]":
        """プロファイルのルール配置と同じ形で集計先を並べて返す。

        抽出ループはシートごとにこれを1度引き、`slots[sec][i].observe(...)`
        と直接叩く。毎ルールでキーのタプルを作って辞書を引く必要が無くなり、
        大量シートでの集計コストが計測できる程度から誤差の範囲まで落ちる。
        """
        cache = getattr(self, "_slots_cache", None)
        if cache is None:
            cache = self._slots_cache = {}
        key = id(profile)
        slots = cache.get(key)
        if slots is None:
            slots = []
            for sec, group in enumerate(profile.rules):
                sec_name = (profile.section_names[sec]
                            if sec < len(profile.section_names) else str(sec))
                row = []
                # 同じセクションに name も目印も同じルールが複数あることが
                # ある(同じ目印を occ で取り分ける書き方)。キーが同じだと
                # 1つの集計に合算され、1シートが「3シート」と数えられ、
                # 当たり率も混ざる。2つ目以降はキーに連番を足して分ける
                # (1つ目のキーは従来どおりなので、重複の無い設定では不変)。
                seen: Counter = Counter()
                for rule in group:
                    base = (sec, rule.name, rule.pattern)
                    nth = seen[base]
                    seen[base] += 1
                    rkey = base if nth == 0 else base + (nth,)
                    st = self.rules.get(rkey)
                    if st is None:
                        st = self.rules[rkey] = RuleStat(
                            section=sec, section_name=sec_name,
                            name=rule.name, pattern=rule.pattern,
                            ordinal=nth + 1)
                    row.append(st)
                slots.append(row)
            cache[key] = slots
        return slots

    def __getstate__(self) -> dict:
        # 事前解決したキャッシュは id() に紐づくのでプロセスを越えて運ばない。
        state = dict(self.__dict__)
        state.pop("_slots_cache", None)
        return state

    def add_rule(self, sheet: str, section: int, section_name: str,
                 rule_name: str, pattern: str, *, candidates: int,
                 hit: bool, value: "Optional[str]") -> None:
        """1ルール分の観測を加える(集計先を都度引く簡便版・API利用者向け)。"""
        key = (section, rule_name, pattern)
        st = self.rules.get(key)
        if st is None:
            st = self.rules[key] = RuleStat(
                section=section, section_name=section_name,
                name=rule_name, pattern=pattern)
        st.observe(sheet, candidates, hit, value)

    def add_unused(self, row: int, col: int, value: str,
                   index=None) -> None:
        """余りセルを位置で数える。

        index を渡すと、位置を新規に覚えるときだけ行の左端セルを引いて
        ラベルの手がかりにする ―― 毎セルで引くと走査中の負荷になるため、
        新規登録時(高々 MAX_UNUSED_SPOTS 回)に限っている。
        """
        key = (row, col)
        spot = self.unused_spots.get(key)
        if spot is None:
            if len(self.unused_spots) >= MAX_UNUSED_SPOTS:
                self.unused_truncated = True
                return
            hint = ""
            if index is not None:
                first = index.first_cell_of_row(row)
                if first is not None and first[0] != col:
                    hint = first[1]
            spot = self.unused_spots[key] = UnusedSpot(row=row, col=col,
                                                      label_hint=hint)
        spot.count += 1
        _sample(spot.samples, value, MAX_SPOT_SAMPLES)

    def add_signature(self, sheet: str, missing: "tuple[str, ...]") -> None:
        """このシートで値が取れなかったルール名の並び ―― シートの類型。"""
        self.sheets += 1
        if missing in self.signatures or len(self.signatures) < MAX_SIGNATURES:
            self.signatures[missing] += 1
            _sample(self.signature_samples.setdefault(missing, []),
                    sheet, MAX_SHEET_SAMPLES)
        else:
            self.signatures_truncated = True

    # ------------------------------------------------------------ 合算
    def merge(self, other: "RunStats") -> None:
        self.sheets += other.sheets
        for key, st in other.rules.items():
            mine = self.rules.get(key)
            if mine is None:
                self.rules[key] = st
            else:
                mine.merge(st)
        for key, spot in other.unused_spots.items():
            mine_spot = self.unused_spots.get(key)
            if mine_spot is None:
                if len(self.unused_spots) >= MAX_UNUSED_SPOTS:
                    self.unused_truncated = True
                    continue
                self.unused_spots[key] = spot
            else:
                mine_spot.count += spot.count
                for s in spot.samples:
                    _sample(mine_spot.samples, s, MAX_SPOT_SAMPLES)
                if not mine_spot.label_hint:
                    mine_spot.label_hint = spot.label_hint
        self.unused_truncated = self.unused_truncated or other.unused_truncated
        for part in (other, *other.other_groups.values()):
            if part.group == self.group:
                mine = self
            else:
                mine = self.other_groups.setdefault(
                    part.group, RunStats(group=part.group))
            mine._merge_signatures(part)
            self.signatures_truncated = (self.signatures_truncated
                                         or mine.signatures_truncated)

    def _merge_signatures(self, other: "RunStats") -> None:
        for sig, n in other.signatures.items():
            if sig in self.signatures or len(self.signatures) < MAX_SIGNATURES:
                self.signatures[sig] += n
                for s in other.signature_samples.get(sig, []):
                    _sample(self.signature_samples.setdefault(sig, []),
                            s, MAX_SHEET_SAMPLES)
            else:
                self.signatures_truncated = True
        self.signatures_truncated = (self.signatures_truncated
                                     or other.signatures_truncated)

    # ------------------------------------------------------------ 参照
    def rule_list(self) -> "list[RuleStat]":
        """ルール一覧(セクション順・記述順に近い安定な並び)。"""
        return [self.rules[k] for k in sorted(self.rules)]

    def dead_rules(self) -> "list[RuleStat]":
        return [s for s in self.rule_list() if s.is_dead()]

    def ambiguous_rules(self) -> "list[RuleStat]":
        return sorted((s for s in self.rule_list() if s.is_ambiguous()),
                      key=lambda s: (-s.cand_many, s.name))

    def constant_rules(self) -> "list[RuleStat]":
        return [s for s in self.rule_list() if s.is_constant()]

    def top_unused_spots(self, n: Optional[int] = None) -> "list[UnusedSpot]":
        spots = sorted(self.unused_spots.values(),
                       key=lambda s: (-s.count, s.row, s.col))
        return spots[:n] if n else spots

    def outlier_sheets(self, max_share: "Optional[float]" = None
                       ) -> "list[tuple]":
        """多数派と違う欠落パターンのシート ―― 別様式の紛れ込みを疑う。

        最頻の類型(=その帳票の標準的な姿)以外を「少数派」として、
        珍しい順に (シート名の例, 欠落ルール名, シート数, 全体比) で返す。

        しきい値で切り捨てないのは、少数派が何%なら注目すべきかが母数で
        変わるため ―― 4枚中1枚(25%)は目立つが、2000枚中5枚(0.25%)も
        見逃せない。強調の線引きは表示側に任せ、ここでは事実を並べる。
        max_share を渡した場合のみ、その割合未満に絞る。

        違う種類の帳票を merge() してあるときは、種類ごとに多数派を決める
        (全体比も、その種類の中での割合)。
        """
        out = []
        for part in (self, *self.other_groups.values()):
            out += part._own_outliers(max_share)
        return sorted(out, key=lambda o: (o[2], o[1]))

    def _own_outliers(self, max_share: "Optional[float]") -> "list[tuple]":
        if not self.signatures:
            return []
        total = sum(self.signatures.values())
        common = self.signatures.most_common(1)[0][0]
        out = []
        for sig, n in sorted(self.signatures.items(),
                             key=lambda kv: (kv[1], kv[0])):
            if sig == common:
                continue
            share = n / total
            if max_share is not None and share >= max_share:
                continue
            out.append((self.signature_samples.get(sig, []), sig, n, share))
        return out
