# -*- coding: utf-8 -*-
"""ドキュメント内のTOML例が実際に通ることを検証する。

ガイドの設定例は「コピーして使う」ものなので、動かない例が載っているのは
バグと同じ。実際に v3 形式の古い例が残っていて、章の冒頭の例がそのまま
では読み込めない状態になっていたことがある ―― その再発防止。

ブロックの種類は内容から判別する:

  demo     … 意図的に不正な例を含む(行頭マーカー ✗ / △ / ◎ で示す)
             → 「✗ の行は本当に落ちる」「それ以外の行は本当に通る」を検証
  fragment … プロファイル文脈が要る断片(rules だけ、条件テーブルだけ 等)
             → 最小のプロファイルで包んでから検証
  full     … [ini] を含む完結した設定 → load_profile まで通す
  other    … 上記以外の完結したTOML(ロケール例など) → 構文のみ検証
"""

from __future__ import annotations

import re
import tomllib
from pathlib import Path

import pytest

from chozu import core

DOCS = [Path("docs/USER_GUIDE.md"), Path("README.md"),
        Path("docs/AGENT_REFERENCE.md")]
#: 意図的に不正・対比を示すためのマーカー(この行は素直にパースできない)
BAD_MARK = "✗"
DEMO_MARKS = (BAD_MARK, "△", "◎")

#: 断片を包むための最小プロファイル
_WRAP_HEAD = '[ini]\nschema_version = 4\n\n[SPEC]\n'
_WRAP_SECTIONS = 'section_headers = [["1.部品", 1]]\n'
_WRAP_RULES = ('rules = [\n  [ { mark = "ダミー", at = [0, 1], name = "d0" } ],\n'
               '  [ { mark = "ダミー", at = [0, 1], name = "d1" } ],\n]\n')


def _is_dangling_reference(msg: str) -> bool:
    """断片ブロック特有の「相方が別ブロックにある」エラーか。

    条件定義だけ・ルールだけを抜き出した例では、参照先が同じブロックに
    無いのが当然。これは例の誤りではないので、断片では許容する。
    """
    # output_columns だけを抜き出した断片は、相方の rules が別ブロックに
    # あるため列数が合わない(テスト側が足すダミーのルールとは対応しない)。
    return (("参照先ルール" in msg) or ("がありません(定義済み" in msg)
            or ("output_columns" in msg and "一致しません" in msg))


def _blocks(path: Path):
    """(通し番号, 本文) のリスト。ドキュメントが無ければ空。"""
    if not path.exists():
        return []
    text = path.read_text(encoding="utf-8")
    return list(enumerate(re.findall(r"```toml\n(.*?)```", text, re.S), 1))


def _all_blocks():
    out = []
    for doc in DOCS:
        for i, body in _blocks(doc):
            out.append(pytest.param(body, id=f"{doc.name}#{i}"))
    return out


def _kind(body: str) -> str:
    if any(m in body for m in DEMO_MARKS):
        return "demo"
    # 同じキーを並べた対比ブロック(書き方A vs 書き方B)。1つのTOMLとしては
    # 重複キーになるため、ブロック単位ではなく行単位で検証する。
    # 省略記号(... / [...])を含む説明用のブロック。埋めるべき箇所を示すのが
    # 目的なので、そのままでは通らないのが正しい。
    if re.search(r"(^|\s|\[)\.\.\.", body, re.M):
        return "elided"
    # 同じテーブル内で同じキーを並べた対比ブロック(書き方A vs 書き方B)。
    # テーブルが違えば同名キーは正当なので、テーブル単位で数える。
    table, seen = "", set()
    for line in body.splitlines():
        stripped = line.strip()
        if stripped.startswith("["):
            table = stripped
            continue
        m = re.match(r"([\w.]+)\s*=", stripped)
        if not m:
            continue
        key = (table, m.group(1))
        if key in seen:
            return "contrast"
        seen.add(key)

    head = body.lstrip()
    if head.startswith("[ini]"):
        return "full"
    if head.startswith("{"):
        return "inline_rule"
    if head.startswith(("rules", "section_headers", "output_columns",
                        "value_replacements", "cleanup", "ignore_words")):
        return "fragment"
    if head.startswith(("[SPEC.", "[rule_groups")):
        return "table_fragment"
    return "other"


def _strip_comment_lines(body: str) -> str:
    """行全体がコメントの行を落とす(図解の罫線コメント対策)。

    ガイドには値の意味を指す罫線コメント(#  │  └─ …)が入る例がある。
    TOML的には無害だが、インラインテーブル1件を包む処理では邪魔になる。
    """
    return "\n".join(l for l in body.splitlines()
                     if l.strip() and not l.lstrip().startswith("#"))


def _wrap(body: str, kind: str) -> str:
    """断片をプロファイル文脈で包んで、完結したTOMLにする。"""
    if kind == "inline_rule":
        # 1ルールのインラインテーブル → セクション0のルールとして置く
        rule = _strip_comment_lines(body).strip()
        return (_WRAP_HEAD + _WRAP_SECTIONS
                + f"rules = [\n  [ {rule} ],\n"
                  '  [ { mark = "ダミー", at = [0, 1], name = "d1" } ],\n]\n')
    if kind == "fragment":
        need_sections = not body.lstrip().startswith("section_headers")
        need_rules = "rules" not in body
        out = _WRAP_HEAD
        if need_sections:
            out += _WRAP_SECTIONS
        out += body
        if need_rules:
            out += "\n" + _WRAP_RULES
        return out
    if kind == "table_fragment":
        # 条件テーブル・rule_groups など。ヘッダは1度だけ付ける。
        head = "[ini]\nschema_version = 4\n\n"
        if re.search(r"^rules\s*=", body, re.M) is None:
            # 条件定義だけ → プロファイル本体を足す
            return head + body + "\n" + "[SPEC]\n" + _WRAP_SECTIONS + _WRAP_RULES
        # rules を含む断片。[SPEC] 直下に来るよう見出しを補う。
        if "[SPEC]" not in body:
            body = body.replace("rules = [",
                                "[SPEC]\n" + _WRAP_SECTIONS + "rules = [", 1)
        return head + body
    return body


@pytest.mark.parametrize("body", _all_blocks())
def test_doc_toml_block_is_valid(body):
    """ドキュメントのTOML例が実際にパースできること。"""
    kind = _kind(body)
    if kind in ("demo", "contrast"):
        pytest.skip("対比・不正例のブロック(行単位で検証する)")
    if kind == "elided":
        pytest.skip("省略記号(...)を含む説明用ブロック")
    src = _wrap(body, kind)
    try:
        tomllib.loads(src)
    except tomllib.TOMLDecodeError as e:  # pragma: no cover - 失敗時のみ
        pytest.fail(f"TOML構文エラー ({kind}): {e}\n---\n{src}")


@pytest.mark.parametrize("body", _all_blocks())
def test_doc_toml_block_loads_as_profile(body):
    """設定として完結している例は load_profile まで通ること。

    構文が通っても、モード名の誤りや条件の参照ミスは load_profile で
    初めて分かる。「コピーすれば動く」ことを保証するにはここまで要る。
    """
    kind = _kind(body)
    if kind in ("demo", "contrast", "other", "elided"):
        pytest.skip("設定ではない/行単位で検証するブロック")
    src = _wrap(body, kind)
    params = tomllib.loads(src)
    profiles = [k for k in params
                if k not in core.RESERVED_TABLES and isinstance(params[k], dict)]
    if not profiles:
        pytest.skip("プロファイルを含まないブロック")
    tmp = Path(pytest.importorskip("tempfile").mkdtemp()) / "doc.toml"
    tmp.write_text(src, encoding="utf-8")
    for name in profiles:
        try:
            core.load_profile(tmp, name)
        except core.ProfileError as e:  # pragma: no cover - 失敗時のみ
            if kind != "full" and _is_dangling_reference(str(e)):
                # 断片ゆえに相方(条件定義/参照先ルール)が別ブロックにある。
                # 完結した例(full)では許さないが、断片では想定内。
                continue
            pytest.fail(f"load_profile 失敗 [{name}] ({kind}): {e}\n---\n{src}")


def _demo_blocks():
    out = []
    for doc in DOCS:
        for i, body in _blocks(doc):
            if any(m in body for m in DEMO_MARKS):
                out.append(pytest.param(body, id=f"{doc.name}#{i}"))
    return out


@pytest.mark.parametrize("body", _demo_blocks())
def test_doc_bad_examples_really_fail(body):
    """「✗」を付けた行は本当にTOML構文エラーになること。

    「これは書けません」という説明が実際に正しいかを検証する。ここが
    ずれていると、読者に誤った回避策を教えることになる。
    """
    checked = 0
    for line in body.splitlines():
        if BAD_MARK not in line:
            continue
        expr = line.split("#")[0].strip()
        if not expr:
            continue
        checked += 1
        with pytest.raises(tomllib.TOMLDecodeError):
            tomllib.loads(expr)
    if checked == 0:
        pytest.skip("✗ 付きの行が無いブロック")


@pytest.mark.parametrize("body", _demo_blocks())
def test_doc_good_examples_in_demo_blocks_parse(body):
    """対比ブロック内の「✗が付いていない行」は実際に通ること。

    推奨として示している書き方(リテラル文字列など)が本当に有効かの検証。
    """
    for line in body.splitlines():
        expr = line.split("#")[0].strip()
        if not expr or BAD_MARK in line or "=" not in expr:
            continue
        try:
            tomllib.loads(expr)
        except tomllib.TOMLDecodeError as e:  # pragma: no cover
            pytest.fail(f"推奨例なのに構文エラー: {line!r}: {e}")


def test_doc_regex_examples_compile():
    """ドキュメント中の mark = '...' の正規表現がコンパイルできること。"""
    bad = []
    for doc in DOCS:
        for i, body in _blocks(doc):
            if BAD_MARK in body:
                continue
            for m in re.finditer(r"mark\s*=\s*('[^']*'|\"[^\"]*\")", body):
                try:
                    value = tomllib.loads(f"x = {m.group(1)}")["x"]
                except tomllib.TOMLDecodeError:
                    continue          # 別テストが扱う
                try:
                    re.compile(value)
                except re.error as e:
                    bad.append(f"{doc.name}#{i}: {value!r}: {e}")
    assert not bad, "\n".join(bad)


BUNDLED_SAMPLES = ["examples/sample.toml", "examples/realistic_sample.toml"]


@pytest.mark.parametrize("path", BUNDLED_SAMPLES)
def test_bundled_sample_profile_loads(path):
    """同梱サンプル(examples/*.toml)が実際に読み込めること。

    README のクイックスタートがそのまま失敗する状態を防ぐ。
    """
    sample = Path(path)
    if not sample.exists():
        pytest.skip(f"{path} がありません")
    names = list(core.list_profiles(sample))
    assert names
    for n in names:
        core.load_profile(sample, n)


@pytest.mark.parametrize("path", BUNDLED_SAMPLES)
def test_bundled_sample_has_no_check_errors(path):
    """同梱サンプルが chozu check をエラーなしで通ること。"""
    from chozu.check import check_messages
    sample = Path(path)
    if not sample.exists():
        pytest.skip(f"{path} がありません")
    errors = [m for m in check_messages(sample) if m[0] == "ERROR"]
    assert not errors, errors


def test_realistic_sample_extracts_as_documented():
    """README に書いた結果(NGはこの4件だけ)が、同梱の現場風サンプルで実際に出ること。"""
    toml = Path("examples/realistic_sample.toml")
    xlsx = Path("examples/realistic_sample.xlsx")
    if not (toml.exists() and xlsx.exists()):
        pytest.skip("examples/realistic_sample.* がありません")
    result = core.extract_workbook(str(xlsx), "SPEC", toml_path=str(toml))
    assert len(result.rows) == 4
    got = {(n.sheet, n.name, n.ng_type) for n in result.ngs if n.ng_type != "UNUSED"}
    assert got == {
        ("仕様_A101", "extra_test", "NG11"),
        ("仕様_A102", "extra_test", "NG11"),
        ("仕様_B202", "width", "NG2"),
        ("仕様_B202", "extra_test", "NG2"),
    }


def test_doc_condition_references_are_defined():
    """ドキュメント全体で、参照している条件名が必ずどこかで定義されていること。

    断片ブロック単体では「相方が別ブロックにある」ため参照ミスを検出でき
    ない。そこでドキュメントを横断して、required = "<条件名>" と
    [<プロファイル>.when.<条件名>] の対応を突き合わせる。
    """
    defined: set[str] = set()
    referenced: dict[str, str] = {}      # 条件名 -> 出典
    for doc in DOCS:
        for i, body in _blocks(doc):
            if any(m in body for m in DEMO_MARKS):
                continue
            for m in re.finditer(r"^\s*\[[\w.\"']+\.when\.([\w]+)\]", body, re.M):
                defined.add(m.group(1))
            for m in re.finditer(r"required\s*=\s*[\"']([^\"']+)[\"']", body):
                referenced.setdefault(m.group(1), f"{doc.name}#{i}")
    missing = {k: v for k, v in referenced.items() if k not in defined}
    assert not missing, (
        f"定義されていない条件名を参照しています: {missing}"
        f"(定義済み: {sorted(defined)})")


def test_doc_condition_rule_targets_exist():
    """条件が指す rule = "<name>" が、ドキュメント内のどこかに存在すること。"""
    names: set[str] = set()
    targets: dict[str, str] = {}
    for doc in DOCS:
        for i, body in _blocks(doc):
            if any(m in body for m in DEMO_MARKS):
                continue
            for m in re.finditer(r"\bname\s*=\s*[\"']([^\"']+)[\"']", body):
                names.add(m.group(1))
            # [<prof>.when.<cond>] 直下の rule = "..." のみを対象にする
            for tbl in re.split(r"\n(?=\[)", body):
                if ".when." not in tbl.split("\n", 1)[0]:
                    continue
                m = re.search(r"^\s*rule\s*=\s*[\"']([^\"']+)[\"']", tbl, re.M)
                if m:
                    targets.setdefault(m.group(1), f"{doc.name}#{i}")
    missing = {k: v for k, v in targets.items() if k not in names}
    assert not missing, (
        f"条件が参照する rule に対応する name がありません: {missing}")


# ---------------------------------------------------------------------------
# ソースの健全性: 同名の定義で静かに上書きしていないか
# ---------------------------------------------------------------------------

def _duplicate_definitions(path: Path):
    """モジュール内・クラス内で同名の関数/メソッドが2回定義されている箇所。

    Python は後の定義で前を静かに上書きするため、編集の取り違えで古い実装が
    生き残っても構文エラーにならない。実際に UI の _open_dashboard が二重
    定義され、新しい実装(集計をダッシュボードへ渡す版)が古い版に上書き
    されて機能が死んでいたことがある ―― その再発防止。
    """
    import ast
    from collections import Counter
    tree = ast.parse(path.read_text(encoding="utf-8"))
    found = []

    def scan(body, scope):
        names = [n.name for n in body
                 if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))]
        for name, count in Counter(names).items():
            if count > 1:
                lines = [n.lineno for n in body
                         if isinstance(n, (ast.FunctionDef,
                                           ast.AsyncFunctionDef))
                         and n.name == name]
                found.append(f"{path.name}: {scope}{name} が {count} 回"
                             f"(行 {lines})")

    scan(tree.body, "")
    for node in ast.walk(tree):
        if isinstance(node, ast.ClassDef):
            scan(node.body, f"{node.name}.")
    return found


def test_no_duplicate_definitions():
    """全モジュールで関数・メソッドの二重定義が無いこと。"""
    src = Path("src/chozu")
    if not src.exists():
        pytest.skip("ソースツリーがありません")
    problems = []
    for py in sorted(src.rglob("*.py")):
        problems.extend(_duplicate_definitions(py))
    assert not problems, "\n".join(problems)


def test_no_duplicate_definitions_in_tests():
    """テスト側も同様(同名テストは静かに片方しか実行されない)。"""
    problems = []
    for py in sorted(Path("tests").glob("*.py")):
        problems.extend(_duplicate_definitions(py))
    assert not problems, "\n".join(problems)


def test_agent_reference_lists_every_config_key():
    """設定に書けるキーが、すべて AGENT_REFERENCE に載っていること。

    AI はこの文書を見て設定を書くので、載っていないキーは「無いもの」として
    扱われる。キーを足したのに文書を直し忘れると、ここで止まる。
    """
    from chozu import core
    ref = (Path(__file__).resolve().parents[1] / "docs" / "AGENT_REFERENCE.md")
    text = ref.read_text(encoding="utf-8")
    keys = (set(core._V4_KEYS) | set(core.KNOWN_PROFILE_KEYS)
            | set(core.COMPOSE_KEYS) | {"rule", "equals", "in", "matches",
                                        "schema_version"})
    missing = sorted(k for k in keys if f"`{k}`" not in text)
    assert not missing, f"AGENT_REFERENCE に載っていないキー: {missing}"
