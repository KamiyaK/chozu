# -*- coding: utf-8 -*-
"""chozu check — 設定TOMLの検証とフォーマット

使い方:
    python chozu_check.py check 設定.toml     # 構文・スキーマ・ルールの検証
    python chozu_check.py fmt   設定.toml     # taploで整形(上書き)
    python chozu_check.py fmt   設定.toml --diff   # 整形結果の差分表示のみ

fmt には外部フォーマッタ taplo を使用する: pip install "chozu[fmt]"
"""

from __future__ import annotations

import argparse
import difflib
import re
import shutil
import subprocess
import sys
from pathlib import Path

from chozu import core
from chozu.i18n import tr


class Message(tuple):
    """検証の指摘1件。(level, where, text) の3要素タプルとして振る舞う。

    従来どおり `for level, where, text in msgs` と展開できる。加えて、
    機械が読むための情報を属性として持つ:

    code  … 指摘の種類を表す固定の文字列("mark-prefix-shadow" など)。
            文言は読みやすさのために変わりうるが、code は変えない。
    fixes … 修正案のリスト(無ければ空)。それぞれ action を持つ辞書で、
            文章を解析しなくても「どのキーを何に変えるか」が分かる。
            候補が複数あるときは複数入る(どれが正しいかは意図次第)。
            適用は決して自動では行わない ―― 提示するだけ。
    rule  … ルールに対する指摘のとき {"name", "mark", "origin"}。
            origin は include 展開前の出どころ(rule_groups の名前など)。
    """

    def __new__(cls, level: str, where: str, text: str, code: str = "",
                fixes: "list[dict] | None" = None,
                rule: "dict | None" = None):
        self = super().__new__(cls, (level, where, text))
        self.code = code
        self.fixes = list(fixes or [])
        self.rule = rule
        return self


def _err(msgs: list, where: str, text: str, code: str = "",
         fixes=None, rule=None) -> None:
    msgs.append(Message("ERROR", where, text, code, fixes, rule))


def _warn(msgs: list, where: str, text: str, code: str = "",
          fixes=None, rule=None) -> None:
    msgs.append(Message("WARN", where, text, code, fixes, rule))


def _set_mark(old: str, new: str, note: str = "") -> dict:
    """「このルールの mark を書き換える」修正案。"""
    fix = {"action": "set_rule_key", "key": "mark", "old": old, "new": new}
    if note:
        fix["note"] = note
    return fix


def _closest(word: str, choices) -> "str | None":
    """綴りの近い候補を1つ返す(十分近いものが無ければ None)。"""
    got = difflib.get_close_matches(word, sorted(choices), n=1, cutoff=0.7)
    return got[0] if got else None


def suspicious_regex(pattern: str) -> "list[str]":
    """コンパイルは通るが意図とずれやすい正規表現を指摘する(文言だけ)。"""
    return [text for _code, text, _fixes in regex_findings(pattern)]


def regex_findings(pattern: str) -> "list[tuple[str, str, list[dict]]]":
    """コンパイルは通るが意図とずれやすい正規表現を指摘する。

    構文エラーは load_profile 側が捕まえるので、ここでは「書けてしまうが
    たいてい書き間違い」というパターンだけを扱う。誤検知を避けるため、
    正当な用法があり得るものは対象にしない。

    戻り値: (code, 文言, 修正案のリスト)。
    """
    notes: list[tuple[str, str, list[dict]]] = []

    # 文字クラス内の | ―― [図|品] は「図 か | か 品」の1文字であって
    # 交替(選択)ではない。ほぼ確実に (図|品) の書き間違い。
    for cls in re.findall(r'(?<!\\)\[([^\]]*)\]', pattern):
        if "|" in cls:
            alt = "|".join(c for c in cls.split("|") if c)
            notes.append((
                "regex-pipe-in-class",
                tr(("文字クラス [{cls}] の中の '|' は交替ではなく「'|' "
                    "という1文字」です。「いずれか」を意図しているなら ({alt})"
                    " と書きます"),
                   cls=cls,
                   alt=alt),
                [_set_mark(pattern,
                           pattern.replace(f"[{cls}]", f"({alt})", 1))]))

    # 日本語(全角)の直後の * ―― 直前1文字の繰り返しになる。
    # 「〜で始まる」を意図した .* の書き忘れであることが多い。
    for m in re.finditer(r'([ぁ-んァ-ヶ一-龠ー])\*', pattern):
        ch = m.group(1)
        head, tail = pattern[:m.start()], pattern[m.end():]
        notes.append((
            "regex-star-after-char",
            tr(("'{ch}*' は「{ch} の0回以上の繰り返し」です。「以降は任意」を意図しているなら "
                "'{ch}.*'、文字としての '*' なら '\\*' と書きます"),
               ch=ch),
            [_set_mark(pattern, f"{head}{ch}.*{tail}", tr("以降は任意")),
             _set_mark(pattern, f"{head}{ch}\\*{tail}",
                       tr("文字としての *"))]))

    return notes


_REGEX_META = set(".^$*+?()[]{}|\\")


def literal_of(pattern: str) -> "str | None":
    """目印の正規表現が「ただの文字列」なら、その文字列を返す。

    `品\\s*番` の `\\s*`(空白ゆれの許容)と末尾の `$` は取り除き、
    `\\(` のようなエスケープは元の文字に戻す。それ以外の正規表現記号が
    残るもの(選択・文字クラス・任意文字など)は、当たる文字列を1つに
    決められないので None。
    """
    text = pattern.replace("\\s*", "")
    if text.endswith("$") and not text.endswith("\\$"):
        text = text[:-1]
    out = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "\\":
            if i + 1 >= len(text) or text[i + 1].isalnum():
                return None             # \d \w などは文字クラス
            out.append(text[i + 1])
            i += 2
            continue
        if ch in _REGEX_META:
            return None
        out.append(ch)
        i += 1
    return "".join(out) or None


def prefix_shadows(group) -> "list[tuple[int, int, str]]":
    """同じセクション内で、目印が別ルールのラベルにも当たる組を探す。

    目印は前方一致で照合されるので、`外径` は「外径公差」というセルにも
    当たる。そちらが先に現れるシートでは、`外径` のルールが公差の値を
    自分の値として取ってしまう ―― NGにはならず、値だけが黙って入れ替わる。

    戻り値: (当たってしまう側のルール番号, 相手のルール番号, 相手のラベル)。
    相手のラベルが文字列として決まる場合だけを対象にする(誤検知を避ける)。
    """
    found: list[tuple[int, int, str]] = []
    literals = [literal_of(r.pattern) for r in group]
    for i, a in enumerate(group):
        for j, b in enumerate(group):
            label = literals[j]
            if i == j or label is None or a.pattern == b.pattern:
                continue
            if literals[i] == label:
                continue                # 表記が違うだけの同じ目印
            if a.regex.match(label):
                found.append((i, j, label))
    return found


def check_messages(toml_path: Path) -> "list[tuple[str, str, str]]":
    """設定TOMLを検証し、(level, where, text) のリストを返す(表示はしない)。

    level は "ERROR" / "WARN"。CLIの check() とUIの検証ボタンが共有する。
    """
    msgs: list[tuple[str, str, str]] = []

    # 1) TOML構文
    if not Path(toml_path).is_file():
        _err(msgs, "(file)", tr("ファイルがありません: {toml_path}", toml_path=toml_path),
             "file-not-found")
        return msgs
    try:
        params = core.read_toml(toml_path)
    except core.ProfileError as e:
        # 構文エラーのほか、UTF-8 以外で保存された設定もここに来る。
        _err(msgs, "(toml)", str(e).replace(f"{Path(toml_path).name}: ", "", 1),
             "toml-syntax")
        return msgs

    # 2) スキーマバージョン
    ver = core.read_schema_version(params)
    if ver is None:
        _warn(msgs, "[ini]", tr(("schema_version がありません(v{SUPPORTED_SCHEMA} "
                                 "とみなされます)"),
                                SUPPORTED_SCHEMA=core.SUPPORTED_SCHEMA),
              "schema-version-missing",
              [{"action": "set_key", "table": "ini", "key": "schema_version",
                "new": core.SUPPORTED_SCHEMA}])
    elif isinstance(ver, bool) or not isinstance(ver, (int, float)):
        _err(msgs, "[ini]", tr("schema_version は整数で書きます: {ver!r}", ver=ver),
             "schema-version-unsupported",
             [{"action": "set_key", "table": "ini", "key": "schema_version",
               "new": core.SUPPORTED_SCHEMA}])
    elif ver > core.SUPPORTED_SCHEMA:
        _err(msgs, "[ini]", tr(("schema_version {ver} は未対応(対応: "
                                "{SUPPORTED_SCHEMA} 以下)"),
                               ver=ver,
                               SUPPORTED_SCHEMA=core.SUPPORTED_SCHEMA),
             "schema-version-unsupported")

    profiles = [k for k in params if k not in core.RESERVED_TABLES]
    if not profiles:
        _err(msgs, "(root)", tr("プロファイルが1つも定義されていません"),
             "no-profiles")

    for name in profiles:
        table = params[name]
        where = f"[{name}]"
        if not isinstance(table, dict):
            _err(msgs, where, tr("テーブルではありません"), "profile-not-table")
            continue

        # 3) 未知キー(タイプミス検出)
        for key in table:
            if key not in core.KNOWN_PROFILE_KEYS:
                near = _closest(key, core.KNOWN_PROFILE_KEYS)
                _warn(msgs, where, tr("未知のキー {key!r}(タイプミス?)", key=key),
                      "unknown-key",
                      [{"action": "rename_key", "old": key, "new": near}]
                      if near else None)

        # 4) プロファイルとして実際にロード(正規表現・構造の検証)
        try:
            profile = core.load_profile(toml_path, name)
        except (ValueError, KeyError) as e:
            _err(msgs, where, str(e), "profile-load")
            continue

        def _about(rule):
            """ルールに対する指摘に添える、ルールの手掛かり。"""
            return {"name": rule.name, "mark": rule.pattern,
                    "origin": profile.provenance.get(id(rule), where)}

        # 5) 条件付き必須の検査
        used_conds = {r.conditional for g in profile.rules for r in g
                      if r.conditional}
        # 合成条件が部品として参照しているものも「使われている」に含める
        # (含めないと、部品の条件が全て未参照と誤検知される)
        for c in profile.conditions.values():
            for key in core.COMPOSE_KEYS:
                used_conds.update(getattr(c, key))
        for cname in profile.conditions:
            if cname not in used_conds:
                _warn(msgs, f"{where}.when.{cname}",
                      tr("定義されていますが、どのルールからも参照されていません"),
                      "condition-unused")
        for cname, cond in profile.conditions.items():
            if cond.is_composite:
                continue
            if cond.equals == "" or (cond.in_ and "" in cond.in_):
                _warn(msgs, f"{where}.when.{cname}",
                      tr("空文字との比較は常に不成立です(値なしの場合は条件不成立として扱われるため)"),
                      "condition-empty-compare")

        # 5b) name の重複検査
        # 同じ name が複数ルールに付くと、CSV列が見分けられなくなるうえ、
        # when の rule="..." がどのルールの値を指すのか不定になる。
        # 条件から参照されている name の重複は実害が確実なのでエラー。
        by_name: dict[str, list[str]] = {}
        for gi, group in enumerate(profile.rules):
            for ri, rule in enumerate(group):
                by_name.setdefault(rule.name, []).append(f"rules[{gi}][{ri}]")
        cond_targets = {c.rule for c in profile.conditions.values()
                        if not c.is_composite}
        for nm, locs in by_name.items():
            if len(locs) < 2:
                continue
            where_list = ", ".join(locs)
            if nm in cond_targets:
                _err(msgs, where,
                     tr(("name {nm!r} が {v}個のルールで重複しています({where_list})"
                         "。when から参照されているため、どの値で条件を判定するか決まりません。"
                         "それぞれ固有の name を付けてください"),
                        nm=nm,
                        v=len(locs),
                        where_list=where_list),
                     "name-duplicate-in-condition")
            else:
                _warn(msgs, where,
                      tr(("name {nm!r} が {v}個のルールで重複しています({where_list})"
                          "。CSVの列が見分けにくくなります(列名だけ分けたい場合は "
                          "column を使えます)"),
                         nm=nm,
                         v=len(locs),
                         where_list=where_list),
                      "name-duplicate")

        # 5c) 条件が参照する name が存在するか(タイプミス検出)
        all_names = set(by_name)
        for cname, cond in profile.conditions.items():
            if cond.is_composite:
                continue            # 合成条件はルールを直接参照しない
            if cond.rule not in all_names:
                near = _closest(cond.rule, all_names)
                _err(msgs, f"{where}.when.{cname}",
                     tr(("rule = {rule!r} に一致するルールがありません(name "
                         "のタイプミス?)"),
                        rule=cond.rule),
                     "condition-rule-missing",
                     [{"action": "set_condition_key", "condition": cname,
                       "key": "rule", "old": cond.rule, "new": near}]
                     if near else None)

        # 6) ルールの追加検査
        n_sections = profile.max_section + 1
        if len(profile.rules) != n_sections:
            _warn(msgs, where,
                  tr("rules グループ数({v}) ≠ セクション数({n_sections})",
                     v=len(profile.rules),
                     n_sections=n_sections),
                  "section-count-mismatch")
        seen: set[tuple] = set()
        for gi, group in enumerate(profile.rules):
            for ri, rule in enumerate(group):
                loc = f"{where} rules[{gi}][{ri}]"
                key = (gi, rule.pattern, rule.name, rule.offsets,
                       rule.mode, rule.occurrence)
                if key in seen:
                    _warn(msgs, loc, tr("完全重複ルール: {pattern!r}", pattern=rule.pattern),
                          "rule-duplicate", [{"action": "remove_rule"}],
                          _about(rule))
                seen.add(key)
                for pos, ofs in enumerate(rule.offsets[:4]):
                    if ofs == "F" and pos < 2:
                        _warn(msgs, loc,
                              tr("\"F\" は終端側(3・4番目)での使用を想定"),
                              "offset-open-start", rule=_about(rule))
                    elif not isinstance(ofs, int) and ofs != "F":
                        _err(msgs, loc, tr("オフセットが不正: {ofs!r}", ofs=ofs),
                             "offset-invalid", rule=_about(rule))
                if rule.mode == core.MODE_RANGE and len(rule.offsets) < 4:
                    _err(msgs, loc, tr("範囲連結モードはオフセット4要素が必要"),
                         "range-offsets-short", rule=_about(rule))
                for code, note, fixes in regex_findings(rule.pattern):
                    _warn(msgs, loc, note, code, fixes, _about(rule))
            # 目印の前方一致による取り違え(同じセクション内)
            for ri, rj, label in prefix_shadows(group):
                rule = group[ri]
                _warn(msgs, f"{where} rules[{gi}][{ri}]",
                      tr(("目印 {pattern!r} は、rules[{gi}][{rj}] "
                          "のラベル {label!r} にも前方一致します。そのセルが先に現れるシートでは "
                          "{name!r} が別項目の値を取ります(NGにはなりません)"
                          "。このラベルだけに当てるなら {v!r} と書きます"),
                         pattern=rule.pattern,
                         gi=gi,
                         rj=rj,
                         label=label,
                         name=rule.name,
                         v=rule.pattern + '$'),
                      "mark-prefix-shadow",
                      [_set_mark(rule.pattern, rule.pattern + "$")],
                      _about(rule))

    return msgs


def split_by_profile(msgs: "list[tuple[str, str, str]]", profiles,
                     ) -> "tuple[list, list]":
    """検証結果を「今回使う品種に関わるもの」と「それ以外」に分ける。

    1つの設定ファイルに複数の品種が入っているとき、使わない品種の誤りで
    実行全体を止めると、関係のない作業まで巻き添えになる。実行を止めるか
    どうかは前者だけで判断し、後者は知らせるだけにするための仕分け。

    ファイル全体に関わるもの(構文エラー、[ini] など品種に属さない指摘)は、
    どの品種にも影響するので必ず前者に入れる。
    戻り値: (関わるもの, それ以外)。どちらも元の並び順を保つ。
    """
    wanted = set(profiles)
    mine, others = [], []
    for msg in msgs:
        m = _WHERE_RE.match(msg[1])
        prof = m.group("profile") if m else None
        if (prof is None or prof in core.RESERVED_TABLES
                or prof in wanted):
            mine.append(msg)
        else:
            others.append(msg)
    return mine, others


#: JSON出力の形式版。読み手が構造の変化を検知できるようにする。
SCHEMA_VERSION = 1

#: where 文字列("[SPEC] rules[1][0]" など)を分解する
_WHERE_RE = re.compile(
    r"^\[(?P<profile>[^\]]+)\]"
    r"(?:\s+rules\[(?P<section>\d+)\]\[(?P<index>\d+)\])?")


def message_to_dict(level: str, where: str, text: str, code: str = "",
                    fixes: "list[dict] | None" = None,
                    rule: "dict | None" = None) -> dict:
    """(level, where, text) を機械可読な辞書にする。

    where は人が読む前提の文字列なので、プロファイル名とルールの位置を
    取り出して別のキーに分ける ―― エージェントが「どのルールを直せば
    よいか」を文字列解析なしに判断できるようにするため。

    section / rule_index は **include 展開後** の位置。TOML上で数えた
    位置とは、rule_groups を取り込んでいると一致しない。TOMLの中から
    該当ルールを探すときは rule(name / mark / origin)を使う。
    """
    rec: dict = {"level": level, "code": code, "where": where,
                 "message": text, "profile": None, "section": None,
                 "rule_index": None, "rule": rule,
                 "fixes": list(fixes or [])}
    m = _WHERE_RE.match(where)
    if m:
        rec["profile"] = m.group("profile")
        if m.group("section") is not None:
            rec["section"] = int(m.group("section"))
            rec["rule_index"] = int(m.group("index"))
    return rec


def check_report(toml_path: Path) -> dict:
    """検証結果を丸ごと辞書で返す(JSON出力・組み込み用)。

    表示や終了コードには関与しない純粋なデータ。CLIの check() と
    `--format json` はどちらもこれを元にする。
    """
    msgs = check_messages(toml_path)
    items = [message_to_dict(*m, code=getattr(m, "code", ""),
                             fixes=getattr(m, "fixes", None),
                             rule=getattr(m, "rule", None)) for m in msgs]
    errors = sum(1 for i in items if i["level"] == "ERROR")
    stamp = core.ConfigStamp.of(toml_path)
    rec: dict = {
        "schema": SCHEMA_VERSION,
        "path": str(Path(toml_path)),
        "ok": errors == 0,
        "errors": errors,
        "warnings": len(items) - errors,
        "messages": items,
    }
    if stamp is not None:
        # どの版の設定を検証したかを結果に残す(取り違え検知)
        rec["config"] = {"path": stamp.path, "mtime": stamp.mtime,
                         "digest": stamp.digest}
    return rec


def check(toml_path: Path) -> int:
    """設定TOMLを検証して結果を表示する。戻り値はエラー件数(CLI用)。"""
    msgs = check_messages(toml_path)
    errors = sum(1 for level, _, _ in msgs if level == "ERROR")
    warns = len(msgs) - errors
    for level, where, text in msgs:
        print(f"{level:5s} {where} {text}")
    print(tr(("--- {name}: エラー {errors}件 / 警告 "
              "{warns}件 ---"),
             name=toml_path.name,
             errors=errors,
             warns=warns))
    return errors


def resolve(toml_path: Path, profile_name: str) -> int:
    """include展開後の実効プロファイルを由来付きで表示する。

    共通部品(rule_groups)を変更する前後でこの出力のdiffを取れば、
    どのプロファイルにどう波及するかを目視できる。
    """
    try:
        prof = core.load_profile(toml_path, profile_name)
    except (ValueError, KeyError) as e:
        print(f"ERROR: {e}")
        return 1
    print(tr(("# 実効プロファイル: [{profile_name}] (include展開済み "
              "/ {name})"),
             profile_name=profile_name,
             name=toml_path.name))
    for gi, group in enumerate(prof.rules):
        name = (prof.section_names[gi]
                if gi < len(prof.section_names) else str(gi))
        print(tr("\n[セクション{gi}] {name}  ({v}ルール)", gi=gi, name=name, v=len(group)))
        for rule in group:
            src = prof.provenance.get(id(rule), f"[{profile_name}]")
            print(f"  {rule.pattern!r:40s} mode:{rule.mode} "
                  f"{list(rule.offsets)!s:22s} {rule.name:24s} "
                  f"occ:{rule.occurrence:3d}  <- {src}")
    return 0


def fmt(toml_path: Path, diff_only: bool = False) -> int:
    """taplo で整形する。taplo未導入なら案内を出す。"""
    exe = shutil.which("taplo")
    if exe is None:
        print(tr("ERROR: taplo が見つかりません。以下でインストールしてください:"))
        print('    pip install "chozu[fmt]"')
        return 1
    args = [exe, "fmt", str(toml_path)]
    if diff_only:
        # --diff 単独ではファイルが書き換わるため --check と併用してドライラン
        args[2:2] = ["--check", "--diff"]
    # taplo は UTF-8 で書く。指定しないと Windows では cp932 で読もうとして、
    # 日本語を含む差分で落ちる(または文字化けする)
    proc = subprocess.run(args, capture_output=True, encoding="utf-8",
                          errors="replace")
    sys.stdout.write(proc.stdout)
    sys.stderr.write(proc.stderr)
    if proc.returncode == 0 and not diff_only:
        print(tr("整形完了: {toml_path}", toml_path=toml_path))
    return proc.returncode


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=tr("chozu 設定TOMLの検証/整形"))
    sub = ap.add_subparsers(dest="cmd", required=True)
    p_check = sub.add_parser("check", help=tr("検証"))
    p_check.add_argument("toml")
    p_check.add_argument("--resolve", metavar="PROFILE", default=None,
                         help=tr("include展開後の実効プロファイルを表示"))
    p_check.add_argument("--format", choices=("text", "json"), default="text",
                         help=tr("出力形式(既定: text)。json は機械処理向け"))
    p_check.add_argument("--indent", action="store_true",
                         help=tr("--format json を整形して出力する"))
    p_fmt = sub.add_parser("fmt", help=tr("taploで整形"))
    p_fmt.add_argument("toml")
    p_fmt.add_argument("--diff", action="store_true",
                       help=tr("上書きせず差分のみ表示"))
    args = ap.parse_args(argv)

    if args.cmd == "check":
        if args.resolve:
            return resolve(Path(args.toml), args.resolve)
        if args.format == "json":
            from chozu import trace_json
            rec = check_report(Path(args.toml))
            trace_json.print_json(rec, indent=args.indent)
            return 0 if rec["ok"] else 1
        return 1 if check(Path(args.toml)) else 0
    return fmt(Path(args.toml), diff_only=args.diff)


if __name__ == "__main__":
    raise SystemExit(main())
